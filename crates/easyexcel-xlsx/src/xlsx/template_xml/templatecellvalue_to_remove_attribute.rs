include!("templatecellvalue_to_remove_attribute/template_cell_value.rs");



include!("templatecellvalue_to_remove_attribute/template_merge_range.rs");

/// 对应 Java：无直接对应对象；Rust 架构扩展。 在 `sheetData` 末尾追加稀疏行并更新 dimension。
///
/// # Errors
///
/// 底层 OOXML、ZIP、XML 或目标 I/O 操作失败，或输入不符合格式约束时返回错误。
pub fn append_sparse_rows(
    xml: &str,
    rows: &[Vec<(usize, TemplateCellValue)>],
    row_heights: &[Option<u16>],
    cell_styles: &[Vec<Option<u32>>],
    absent_rows: &[bool],
) -> Result<(String, u32)> {
    let xml = expand_self_closing_sheet_data(xml)?;
    let sheet_data_end = xml
        .find("</sheetData>")
        .ok_or_else(|| Error::Xlsx("worksheet does not contain sheetData".to_owned()))?;
    let maximum = worksheet_max_row(&xml[..sheet_data_end]);
    let next_row = if maximum == 0 && !xml[..sheet_data_end].contains("<row") {
        1usize
    } else {
        maximum.saturating_add(1)
    };
    let mut appended = String::new();
    for (row_offset, values) in rows.iter().enumerate() {
        let row_index = next_row + row_offset;
        if absent_rows.get(row_offset).copied().unwrap_or(false) {
            continue;
        }
        if let Some(height) = row_heights.get(row_offset).copied().flatten() {
            let _ = write!(
                appended,
                "<row r=\"{row_index}\" ht=\"{height}\" customHeight=\"1\">"
            );
        } else {
            let _ = write!(appended, "<row r=\"{row_index}\">");
        }
        for (cell_offset, (physical_index, value)) in values.iter().enumerate() {
            let reference = format!("{}{row_index}", column_name(physical_index + 1));
            let style = cell_styles
                .get(row_offset)
                .and_then(|styles| styles.get(cell_offset))
                .copied()
                .flatten();
            appended.push_str(&render_cell(&reference, value, style));
        }
        appended.push_str("</row>");
    }
    let expanded = format!(
        "{}{}{}",
        &xml[..sheet_data_end],
        appended,
        &xml[sheet_data_end..]
    );
    let next = u32::try_from(next_row.saturating_add(rows.len())).unwrap_or(u32::MAX);
    Ok((update_worksheet_dimension(&expanded), next))
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 添加或更新工作表列宽定义。
///
/// # Errors
///
/// 底层 OOXML、ZIP、XML 或目标 I/O 操作失败，或输入不符合格式约束时返回错误。
pub fn apply_column_widths(xml: &str, widths: &[(u16, u16)]) -> Result<String> {
    let mut tags = String::new();
    for (column, width) in widths {
        let one_based = u32::from(*column) + 1;
        let _ = write!(
            tags,
            "<col min=\"{one_based}\" max=\"{one_based}\" width=\"{width}\" customWidth=\"1\"/>"
        );
    }
    if let Some(end) = xml.find("</cols>") {
        return Ok(format!("{}{}{}", &xml[..end], tags, &xml[end..]));
    }
    if let Some(start) = xml.find("<cols") {
        let relative_end = xml[start..]
            .find("/>")
            .ok_or_else(|| Error::Xlsx("worksheet contains malformed cols element".to_owned()))?;
        let end = start + relative_end + 2;
        return Ok(format!(
            "{}<cols>{}</cols>{}",
            &xml[..start],
            tags,
            &xml[end..]
        ));
    }
    let insertion = xml
        .find("<sheetData")
        .ok_or_else(|| Error::Xlsx("worksheet does not contain sheetData".to_owned()))?;
    Ok(format!(
        "{}<cols>{}</cols>{}",
        &xml[..insertion],
        tags,
        &xml[insertion..]
    ))
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 添加工作表合并区域并维护 `count`。
///
/// # Errors
///
/// 底层 OOXML、ZIP、XML 或目标 I/O 操作失败，或输入不符合格式约束时返回错误。
pub fn apply_merge_ranges(xml: &str, ranges: &[TemplateMergeRange]) -> Result<String> {
    let refs = ranges
        .iter()
        .map(|range| {
            format!(
                "{}{}:{}{}",
                column_name(usize::from(range.first_column) + 1),
                range.first_row + 1,
                column_name(usize::from(range.last_column) + 1),
                range.last_row + 1
            )
        })
        .filter(|reference| !xml.contains(&format!("ref=\"{reference}\"")))
        .collect::<Vec<_>>();
    if refs.is_empty() {
        return Ok(xml.to_owned());
    }
    let mut tags = String::new();
    for reference in &refs {
        let _ = write!(tags, "<mergeCell ref=\"{reference}\"/>");
    }
    if let Some(start) = xml.find("<mergeCells") {
        let tag_end = start
            + xml[start..]
                .find('>')
                .ok_or_else(|| Error::Xlsx("malformed mergeCells element".to_owned()))?;
        let close = xml[tag_end + 1..]
            .find("</mergeCells>")
            .map(|offset| tag_end + 1 + offset)
            .ok_or_else(|| Error::Xlsx("malformed mergeCells element".to_owned()))?;
        let current_count = attribute_value(&xml[start..=tag_end], "count")
            .and_then(|count| count.parse::<usize>().ok())
            .unwrap_or_else(|| xml[tag_end + 1..close].matches("<mergeCell").count());
        let new_count = current_count.saturating_add(refs.len());
        let mut updated = xml.to_owned();
        if let Some(count) = attribute_value(&xml[start..=tag_end], "count") {
            updated = updated.replacen(
                &format!(" count=\"{count}\""),
                &format!(" count=\"{new_count}\""),
                1,
            );
        }
        let close = updated
            .find("</mergeCells>")
            .ok_or_else(|| Error::Xlsx("malformed mergeCells element".to_owned()))?;
        return Ok(format!(
            "{}{}{}",
            &updated[..close],
            tags,
            &updated[close..]
        ));
    }
    let insertion = xml
        .find("</sheetData>")
        .map(|index| index + "</sheetData>".len())
        .ok_or_else(|| Error::Xlsx("worksheet does not contain sheetData".to_owned()))?;
    Ok(format!(
        "{}<mergeCells count=\"{}\">{}</mergeCells>{}",
        &xml[..insertion],
        refs.len(),
        tags,
        &xml[insertion..]
    ))
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 渲染一个 `SpreadsheetML` 单元格。
#[must_use]
pub fn render_cell(reference: &str, value: &TemplateCellValue, style: Option<u32>) -> String {
    let style_attribute = style
        .map(|index| format!(" s=\"{index}\""))
        .unwrap_or_default();
    let start = format!("<c r=\"{reference}\"{style_attribute}>");
    match value {
        TemplateCellValue::Empty => format!("{start}</c>"),
        TemplateCellValue::Text(text) => format!(
            "<c r=\"{reference}\"{style_attribute} t=\"inlineStr\"><is><t>{}</t></is></c>",
            escape_xml(text)
        ),
        TemplateCellValue::Bool(flag) => format!(
            "<c r=\"{reference}\"{style_attribute} t=\"b\"><v>{}</v></c>",
            u8::from(*flag)
        ),
        TemplateCellValue::Number(number) => format!("{start}<v>{number}</v></c>"),
        TemplateCellValue::Date(value) => {
            format!("<c r=\"{reference}\"{style_attribute} t=\"d\"><v>{value}</v></c>")
        }
        TemplateCellValue::Formula(formula) => {
            format!("{start}<f>{}</f></c>", escape_xml(formula))
        }
        TemplateCellValue::Error(error) => format!(
            "<c r=\"{reference}\"{style_attribute} t=\"e\"><v>{}</v></c>",
            escape_xml(error)
        ),
        TemplateCellValue::RichText(value) => format!(
            "<c r=\"{reference}\"{style_attribute} t=\"inlineStr\">{}</c>",
            value.inline_string_xml()
        ),
        TemplateCellValue::Comment { value, .. }
        | TemplateCellValue::Hyperlink { value, .. }
        | TemplateCellValue::Images { value, .. } => render_cell(reference, value, style),
    }
}

/// 在工作表 XML 中新增或替换一个绝对坐标单元格，并保留原有样式索引。
///
/// # Errors
///
/// 工作表缺少 `sheetData`、坐标越界或 XML 结构不完整时返回错误。
pub fn set_cell_value(
    xml: &str,
    zero_based_row: u32,
    zero_based_column: u16,
    value: &TemplateCellValue,
) -> Result<String> {
    let one_based_row = usize::try_from(zero_based_row)
        .unwrap_or(usize::MAX)
        .checked_add(1)
        .ok_or_else(|| Error::Xlsx("worksheet row index overflow".to_owned()))?;
    let one_based_column = usize::from(zero_based_column) + 1;
    let reference = format!("{}{one_based_row}", column_name(one_based_column));

    for (start, end, cell) in all_cells(xml) {
        if attribute_value(cell, "r") == Some(reference.as_str()) {
            let style = attribute_value(cell, "s").and_then(|value| value.parse::<u32>().ok());
            let replacement = render_cell(&reference, value, style);
            return Ok(update_worksheet_dimension(&format!(
                "{}{}{}",
                &xml[..start],
                replacement,
                &xml[end..]
            )));
        }
    }

    let row_marker = format!(" r=\"{one_based_row}\"");
    let mut search = 0;
    while let Some(relative) = xml[search..].find("<row") {
        let row_start = search + relative;
        let row_open_end = xml[row_start..]
            .find('>')
            .map(|offset| row_start + offset + 1)
            .ok_or_else(|| Error::Xlsx("worksheet row start tag is incomplete".to_owned()))?;
        let row_open = &xml[row_start..row_open_end];
        if row_open.contains(&row_marker) {
            let row_end = xml[row_open_end..]
                .find("</row>")
                .map(|offset| row_open_end + offset)
                .ok_or_else(|| Error::Xlsx("worksheet row end tag is missing".to_owned()))?;
            let replacement = render_cell(&reference, value, None);
            return Ok(update_worksheet_dimension(&format!(
                "{}{}{}",
                &xml[..row_end],
                replacement,
                &xml[row_end..]
            )));
        }
        search = row_open_end;
    }

    let expanded = expand_self_closing_sheet_data(xml)?;
    let sheet_data_end = expanded
        .find("</sheetData>")
        .ok_or_else(|| Error::Xlsx("worksheet does not contain sheetData".to_owned()))?;
    let row = format!(
        "<row r=\"{one_based_row}\">{}</row>",
        render_cell(&reference, value, None)
    );
    Ok(update_worksheet_dimension(&format!(
        "{}{}{}",
        &expanded[..sheet_data_end],
        row,
        &expanded[sheet_data_end..]
    )))
}

/// 添加或更新 OOXML 工作表保护元素。
///
/// # Errors
///
/// 工作表 XML 缺少根结束标签时返回错误。
pub fn apply_sheet_protection(xml: &str, password: &str) -> Result<String> {
    let hash = legacy_password_hash(password);
    let protection = format!(
        "<sheetProtection password=\"{hash:04X}\" sheet=\"1\" objects=\"1\" scenarios=\"1\"/>"
    );
    if let Some(start) = xml.find("<sheetProtection") {
        let end = xml[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("sheetProtection tag is incomplete".to_owned()))?;
        return Ok(format!("{}{}{}", &xml[..start], protection, &xml[end..]));
    }
    if let Some(sheet_data_end) = xml.find("</sheetData>") {
        let insert = sheet_data_end + "</sheetData>".len();
        return Ok(format!("{}{}{}", &xml[..insert], protection, &xml[insert..]));
    }
    let end = xml
        .rfind("</worksheet>")
        .ok_or_else(|| Error::Xlsx("worksheet end tag is missing".to_owned()))?;
    Ok(format!("{}{}{}", &xml[..end], protection, &xml[end..]))
}

fn legacy_password_hash(password: &str) -> u16 {
    let utf16: Vec<u16> = password.encode_utf16().collect();
    let mut hash = 0_u16;
    for value in utf16.iter().rev() {
        hash = hash.rotate_left(1) ^ *value;
    }
    hash ^= u16::try_from(utf16.len()).unwrap_or(u16::MAX);
    hash ^ 0xCE4B
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 设置既有单元格的样式索引（保留单元格值）。
///
/// # Errors
///
/// 找不到指定单元格或 XML 不完整时返回错误。
pub fn set_cell_style_index(sheet_xml: &str, reference: &str, style: u32) -> Result<String> {
    for (start, end, cell) in all_cells(sheet_xml) {
        if attribute_value(cell, "r") == Some(reference) {
            let replacement = if attribute_value(cell, "s").is_some() {
                replace_attribute(cell, "s", &style.to_string())
            } else {
                let Some(pos) = cell.find('>') else {
                    return Err(Error::Xlsx("cell start tag is incomplete".to_owned()));
                };
                format!("{} s=\"{}\"{}", &cell[..pos], style, &cell[pos..])
            };
            return Ok(format!(
                "{}{}{}",
                &sheet_xml[..start],
                replacement,
                &sheet_xml[end..]
            ));
        }
    }
    Err(Error::Xlsx(format!("cell {reference} not found")))
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 查找既有单元格的样式索引。
#[must_use]
pub fn cell_style_index(sheet_xml: &str, reference: &str) -> Option<usize> {
    let marker = format!("<c r=\"{reference}\"");
    let (_, cell) = sheet_xml.split_once(&marker)?;
    let tag = cell.split_once('>')?.0;
    attribute_value(tag, "s")?.parse().ok()
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 返回工作表中最大的显式一基行号。
#[must_use]
pub fn worksheet_max_row(xml: &str) -> usize {
    let mut maximum = 0usize;
    let mut remaining = xml;
    while let Some(start) = remaining.find("<row") {
        remaining = &remaining[start + 4..];
        let Some(end) = remaining.find('>') else {
            break;
        };
        if let Some(index) =
            attribute_value(&remaining[..end], "r").and_then(|value| value.parse::<usize>().ok())
        {
            maximum = maximum.max(index);
        }
        remaining = &remaining[end + 1..];
    }
    maximum
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 将一基列号转换为 Excel 列名。
#[must_use]
pub fn column_name(mut column: usize) -> String {
    let mut name = String::new();
    while column > 0 {
        let remainder = (column - 1) % 26;
        name.insert(0, char::from(b'A' + u8::try_from(remainder).unwrap_or(0)));
        column = (column - 1) / 26;
    }
    name
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 XML 转义文本。
#[must_use]
pub fn escape_xml(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 展开自闭合 `sheetData` 元素。
///
/// # Errors
///
/// 底层 OOXML、ZIP、XML 或目标 I/O 操作失败，或输入不符合格式约束时返回错误。
pub fn expand_self_closing_sheet_data(xml: &str) -> Result<String> {
    if xml.contains("</sheetData>") {
        return Ok(xml.to_owned());
    }
    let start = xml
        .find("<sheetData")
        .ok_or_else(|| Error::Xlsx("worksheet does not contain sheetData".to_owned()))?;
    let after = &xml[start..];
    let relative_end = after
        .find("/>")
        .ok_or_else(|| Error::Xlsx("worksheet does not contain sheetData".to_owned()))?;
    if after[..relative_end].contains('>') {
        return Err(Error::Xlsx(
            "worksheet does not contain sheetData".to_owned(),
        ));
    }
    let end = start + relative_end;
    Ok(format!(
        "{}{}></sheetData>{}",
        &xml[..start],
        &xml[start..end],
        &xml[end + 2..]
    ))
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 根据显式单元格引用更新 worksheet dimension。
#[must_use]
pub fn update_worksheet_dimension(xml: &str) -> String {
    let mut bounds: Option<(usize, usize, usize, usize)> = None;
    for (_, _, cell) in all_cells(xml) {
        let Some(reference) = attribute_value(cell, "r") else {
            continue;
        };
        let Some((column, row)) = parse_cell_reference(reference) else {
            continue;
        };
        bounds = Some(bounds.map_or((column, row, column, row), |current| {
            (
                current.0.min(column),
                current.1.min(row),
                current.2.max(column),
                current.3.max(row),
            )
        }));
    }
    let Some((first_column, first_row, last_column, last_row)) = bounds else {
        return xml.to_owned();
    };
    let reference = format!(
        "{}{}:{}{}",
        column_name(first_column),
        first_row,
        column_name(last_column),
        last_row
    );
    replace_tag_attribute(xml, "dimension", "ref", &reference)
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 解析 A1 引用为一基 `(column, row)`。
#[must_use]
pub fn parse_cell_reference(reference: &str) -> Option<(usize, usize)> {
    let normalized = reference.replace('$', "");
    let split = normalized.bytes().position(|byte| byte.is_ascii_digit())?;
    if split == 0
        || !normalized[..split]
            .bytes()
            .all(|byte| byte.is_ascii_alphabetic())
    {
        return None;
    }
    let column = normalized[..split]
        .bytes()
        .try_fold(0_usize, |value, byte| {
            value
                .checked_mul(26)?
                .checked_add(usize::from(byte.to_ascii_uppercase() - b'A' + 1))
        })?;
    if column > 16_384 {
        return None;
    }
    let row = normalized[split..].parse::<usize>().ok()?;
    (row > 0).then_some((column, row))
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 从 XML 开始标签片段读取双引号属性值。
#[must_use]
pub fn attribute_value<'a>(xml: &'a str, attribute: &str) -> Option<&'a str> {
    let marker = format!(" {attribute}=\"");
    let (_, value) = xml.split_once(&marker)?;
    value.split_once('"').map(|(value, _)| value)
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 返回 XML 片段内全部完整单元格元素及字节区间。
#[must_use]
pub fn all_cells(xml: &str) -> Vec<(usize, usize, &str)> {
    let mut cells = Vec::new();
    let mut offset = 0;
    while let Some((start, end)) = find_next_cell(xml, offset) {
        cells.push((start, end, &xml[start..end]));
        offset = end;
    }
    cells
}

fn find_next_cell(xml: &str, from: usize) -> Option<(usize, usize)> {
    let bytes = xml.as_bytes();
    let mut search = from;
    while search < xml.len() {
        let relative = xml[search..].find("<c")?;
        let start = search + relative;
        let after_c = start + 2;
        let next = *bytes.get(after_c)?;
        if !matches!(next, b' ' | b'\t' | b'\n' | b'\r' | b'/' | b'>') {
            search = after_c;
            continue;
        }
        let relative_gt = xml[after_c..].find('>')?;
        let gt = after_c + relative_gt;
        if gt > start && bytes[gt - 1] == b'/' {
            return Some((start, gt + 1));
        }
        let relative_end = xml[gt..].find("</c>")?;
        return Some((start, gt + relative_end + 4));
    }
    None
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 返回简单 XML 元素的文本内容。
#[must_use]
pub fn element_value<'a>(xml: &'a str, element: &str) -> Option<&'a str> {
    let start_marker = format!("<{element}>");
    let end_marker = format!("</{element}>");
    let start = xml.find(&start_marker)? + start_marker.len();
    let end = start + xml[start..].find(&end_marker)?;
    Some(&xml[start..end])
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 替换开始标签中的双引号属性值；属性不存在时保持原文。
#[must_use]
pub fn replace_attribute(xml: &str, attribute: &str, value: &str) -> String {
    let Some(current) = attribute_value(xml, attribute) else {
        return xml.to_owned();
    };
    xml.replacen(
        &format!(" {attribute}=\"{current}\""),
        &format!(" {attribute}=\"{value}\""),
        1,
    )
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 替换指定开始标签中的属性值。
#[must_use]
pub fn replace_tag_attribute(xml: &str, tag: &str, attribute: &str, value: &str) -> String {
    let marker = format!("<{tag}");
    let Some(start) = xml.find(&marker) else {
        return xml.to_owned();
    };
    let Some(relative_end) = xml[start..].find('>') else {
        return xml.to_owned();
    };
    let end = start + relative_end + 1;
    let replaced = replace_attribute(&xml[start..end], attribute, value);
    format!("{}{}{}", &xml[..start], replaced, &xml[end..])
}

/// 对应 Java：无直接对应对象；Rust 架构扩展。 删除开始标签中的双引号属性；属性不存在时保持原文。
#[must_use]
pub fn remove_attribute(xml: &str, attribute: &str) -> String {
    let Some(current) = attribute_value(xml, attribute) else {
        return xml.to_owned();
    };
    xml.replacen(&format!(" {attribute}=\"{current}\""), "", 1)
}

/// Insert or replace one XML attribute in an open tag.
fn upsert_attribute(tag: &str, name: &str, value: &str) -> String {
    let needle = format!(" {name}=\"");
    if let Some(index) = tag.find(&needle) {
        let value_start = index + needle.len();
        if let Some(relative_end) = tag[value_start..].find('\"') {
            let value_end = value_start + relative_end;
            return format!("{}{}{}", &tag[..value_start], value, &tag[value_end..]);
        }
    }
    if let Some(index) = tag.rfind("/>" ) {
        return format!("{} {}=\"{}\"{}", &tag[..index], name, value, &tag[index..]);
    }
    if let Some(index) = tag.rfind('>') {
        return format!("{} {}=\"{}\"{}", &tag[..index], name, value, &tag[index..]);
    }
    tag.to_owned()
}

/// Remove the given A1 merge refs from a worksheet's `mergeCells` element and
/// fix its `count`; removes the element entirely when no range is left.
///
/// # Errors
///
/// Returns an error when the mergeCells element is malformed.
pub fn remove_merge_ranges(xml: &str, refs: &[String]) -> Result<String> {
    let Some(start) = xml.find("<mergeCells") else {
        return Ok(xml.to_owned());
    };
    let open_end = xml[start..]
        .find('>')
        .map(|offset| start + offset + 1)
        .ok_or_else(|| Error::Xlsx("malformed mergeCells element".to_owned()))?;
    if xml[start..open_end].ends_with("/>") {
        return Ok(xml.to_owned());
    }
    let close_tag = "</mergeCells>";
    let close = xml[open_end..]
        .find(close_tag)
        .map(|offset| open_end + offset)
        .ok_or_else(|| Error::Xlsx("malformed mergeCells element".to_owned()))?;
    let inner = &xml[open_end..close];
    let mut kept = String::new();
    let mut count = 0usize;
    let mut cursor = 0usize;
    while let Some(relative) = inner[cursor..].find("<mergeCell") {
        let element_start = cursor + relative;
        let element_end = inner[element_start..]
            .find('>')
            .map(|offset| element_start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed mergeCell element".to_owned()))?;
        let element = &inner[element_start..element_end];
        let reference = attribute_value(element, "ref").unwrap_or("");
        if !refs.iter().any(|candidate| candidate == reference) {
            kept.push_str(element);
            count += 1;
        }
        cursor = element_end;
    }
    let after = &xml[close + close_tag.len()..];
    if count == 0 {
        return Ok(format!("{}{}", &xml[..start], after));
    }
    Ok(format!(
        "{}<mergeCells count=\"{count}\">{kept}</mergeCells>{}",
        &xml[..start], after
    ))
}

/// Set row heights in points for zero-based row indexes.
///
/// Existing `row` elements get `ht` + `customHeight="1"`; a missing row element
/// is inserted in sorted position as a self-closing `<row .../>`.
///
/// # Errors
///
/// Returns an error when a row start tag is malformed.
pub fn apply_row_heights(xml: &str, heights: &[(u32, f64)]) -> Result<String> {
    let mut out = xml.to_owned();
    for &(row_index, height) in heights {
        let row = row_index.saturating_add(1);
        let needle = format!("<row r=\"{row}\"");
        let height_text = format!("{height}");
        if let Some(position) = out.find(&needle) {
            let tag_end = out[position..]
                .find('>')
                .map(|offset| position + offset + 1)
                .ok_or_else(|| Error::Xlsx("malformed row start tag".to_owned()))?;
            let tag = out[position..tag_end].to_owned();
            let mut new_tag = upsert_attribute(&tag, "ht", &height_text);
            new_tag = upsert_attribute(&new_tag, "customHeight", "1");
            out = format!("{}{}{}", &out[..position], new_tag, &out[tag_end..]);
            continue;
        }
        let new_row = format!(
            "<row r=\"{row}\" ht=\"{height_text}\" customHeight=\"1\"/>"
        );
        let mut insert_at = None;
        let mut search = 0usize;
        while let Some(relative) = out[search..].find("<row ") {
            let start = search + relative;
            let end = out[start..]
                .find('>')
                .map(|offset| start + offset + 1)
                .unwrap_or(out.len());
            if let Some(value) = attribute_value(&out[start..end], "r")
                .and_then(|value| value.parse::<usize>().ok())
            {
                if value > row as usize {
                    insert_at = Some(start);
                    break;
                }
            }
            search = end;
        }
        let at = insert_at
            .or_else(|| out.find("</sheetData>"))
            .ok_or_else(|| Error::Xlsx("worksheet does not contain sheetData".to_owned()))?;
        out = format!("{}{}{}", &out[..at], new_row, &out[at..]);
    }
    Ok(out)
}

/// Set `calcPr@fullCalcOnLoad` on workbook XML (insert calcPr when missing).
///
/// # Errors
///
/// Returns an error when the workbook root end tag is missing.
pub fn apply_full_calc_on_load(workbook_xml: &str, enabled: bool) -> Result<String> {
    let value = if enabled { "1" } else { "0" };
    if let Some(start) = workbook_xml.find("<calcPr") {
        let end = workbook_xml[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed calcPr element".to_owned()))?;
        let tag = workbook_xml[start..end].to_owned();
        let new_tag = upsert_attribute(&tag, "fullCalcOnLoad", value);
        return Ok(format!(
            "{}{}{}",
            &workbook_xml[..start],
            new_tag,
            &workbook_xml[end..]
        ));
    }
    let end = workbook_xml
        .rfind("</workbook>")
        .ok_or_else(|| Error::Xlsx("workbook end tag is missing".to_owned()))?;
    Ok(format!(
        "{}<calcPr fullCalcOnLoad=\"{value}\"/>{}",
        &workbook_xml[..end],
        &workbook_xml[end..]
    ))
}

/// Shift the row number in a plain A1 reference (`A5`, `$A$5`) by `count` when
/// the row is at or below `start_row_1` (1-based).
#[must_use]
pub fn shift_a1_row_text(reference: &str, start_row_1: u32, count: u32) -> String {
    let Some(position) = reference.find(|c: char| c.is_ascii_digit()) else {
        return reference.to_owned();
    };
    let Ok(row) = reference[position..].parse::<u32>() else {
        return reference.to_owned();
    };
    if row >= start_row_1 {
        format!("{}{}", &reference[..position], row.saturating_add(count))
    } else {
        reference.to_owned()
    }
}

/// Shift the row numbers of every A1 range in a space-separated sqref
/// (e.g. `A1:B2 C3`).
#[must_use]
pub fn shift_sqref_rows(sqref: &str, start_row_1: u32, count: u32) -> String {
    sqref
        .split_whitespace()
        .map(|token| {
            let mut parts = token.split(':');
            let first = parts.next().unwrap_or("");
            let first_shifted = shift_a1_row_text(first, start_row_1, count);
            match parts.next() {
                Some(second) => format!(
                    "{first_shifted}:{}",
                    shift_a1_row_text(second, start_row_1, count)
                ),
                None => first_shifted,
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}

/// Parse one A1 cell reference starting at byte `start`; returns `(end, row)`.
fn parse_a1_reference_at(s: &str, start: usize) -> Option<(usize, u32)> {
    let bytes = s.as_bytes();
    let mut j = start;
    if j < bytes.len() && bytes[j] == b'$' {
        j += 1;
    }
    let letters_start = j;
    while j < bytes.len() && bytes[j].is_ascii_alphabetic() {
        j += 1;
    }
    let letters = &s[letters_start..j];
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    if j < bytes.len() && bytes[j] == b'$' {
        j += 1;
    }
    let digits_start = j;
    while j < bytes.len() && bytes[j].is_ascii_digit() {
        j += 1;
    }
    if digits_start == j {
        return None;
    }
    let row: u32 = s[digits_start..j].parse().ok()?;
    if row == 0 {
        return None;
    }
    if j < bytes.len()
        && (bytes[j].is_ascii_alphanumeric() || bytes[j] == b'_' || bytes[j] == b'(')
    {
        return None;
    }
    let mut column: u32 = 0;
    for byte in letters.bytes() {
        column = column
            .checked_mul(26)?
            .checked_add(u32::from(byte.to_ascii_uppercase() - b'A' + 1))?;
    }
    if column > 16_384 {
        return None;
    }
    Some((j, row))
}

/// Decode XML character entities in a sheet-name token (Excel escapes CJK as
/// numeric character references such as `&#26126;`).
fn decode_xml_entities(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut i = 0usize;
    while i < text.len() {
        if text.as_bytes()[i] == b'&' {
            if let Some(end) = text[i..].find(';') {
                let entity = &text[i + 1..i + end];
                let replacement = match entity {
                    "amp" => Some('&'.to_string()),
                    "lt" => Some('<'.to_string()),
                    "gt" => Some('>'.to_string()),
                    "quot" => Some('"'.to_string()),
                    "apos" => Some('\''.to_string()),
                    _ => {
                        if let Some(hex) = entity.strip_prefix("#x").or_else(|| entity.strip_prefix("#X")) {
                            u32::from_str_radix(hex, 16).ok().and_then(char::from_u32).map(|c| c.to_string())
                        } else if let Some(dec) = entity.strip_prefix('#') {
                            dec.parse::<u32>().ok().and_then(char::from_u32).map(|c| c.to_string())
                        } else {
                            None
                        }
                    }
                };
                if let Some(replacement) = replacement {
                    out.push_str(&replacement);
                    i += end + 1;
                    continue;
                }
            }
        }
        let ch = text[i..].chars().next().unwrap_or('\0');
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}

/// Shift A1 row references in a formula text by `count` for rows >= start_row_1.
///
/// Quoted (`'My Sheet'!A1`) and unquoted (`Sheet1!A1`) sheet-qualified refs
/// are shifted only when they point at `sheet_name`.  When `unqualified` is
/// true unqualified references are treated as this sheet (a formula on the
/// sheet being inserted into); when false only qualified references to
/// `sheet_name` move (formulas on other sheets / defined names).
///
/// String literals and quoted sheet names are left untouched.
fn map_formula_rows(
    formula: &str,
    sheet_name: &str,
    unqualified: bool,
    transform: &dyn Fn(&str) -> String,
) -> String {
    if formula.is_empty() {
        return String::new();
    }
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len());
    let mut i = 0usize;
    while i < bytes.len() {
        let byte = bytes[i];
        if byte == b'"' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    if i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                        i += 2;
                        continue;
                    }
                    i += 1;
                    break;
                }
                i += 1;
            }
            out.push_str(&formula[start..i.min(formula.len())]);
            continue;
        }
        if byte == b'\'' {
            let start = i;
            let mut j = i + 1;
            while j < bytes.len() {
                if bytes[j] == b'\'' {
                    if j + 1 < bytes.len() && bytes[j + 1] == b'\'' {
                        j += 2;
                        continue;
                    }
                    break;
                }
                j += 1;
            }
            if j + 1 < bytes.len() && bytes[j + 1] == b'!' {
                let name = decode_xml_entities(&formula[start + 1..j].replace("''", "'"));
                out.push_str(&formula[start..j + 2]);
                i = j + 2;
                if name == sheet_name {
                    if let Some((end, _row)) = parse_a1_reference_at(formula, i) {
                        out.push_str(&transform(&formula[i..end]));
                        i = end;
                    }
                }
                continue;
            }
            let end = (j + 1).min(formula.len());
            out.push_str(&formula[start..end]);
            i = end;
            continue;
        }
        if byte.is_ascii_alphabetic() || byte == b'_' || byte == b'$' {
            let mut j = i;
            while j < bytes.len()
                && (bytes[j].is_ascii_alphanumeric() || bytes[j] == b'_' || bytes[j] == b'.')
            {
                j += 1;
            }
            if j < bytes.len() && bytes[j] == b'!' && j > i && !bytes[i].is_ascii_digit() {
                let name = decode_xml_entities(&formula[i..j]);
                out.push_str(&formula[i..j + 1]);
                i = j + 1;
                if name == sheet_name {
                    if let Some((end, _row)) = parse_a1_reference_at(formula, i) {
                        out.push_str(&transform(&formula[i..end]));
                        i = end;
                    }
                }
                continue;
            }
            if let Some((end, _row)) = parse_a1_reference_at(formula, i) {
                if unqualified {
                    out.push_str(&transform(&formula[i..end]));
                } else {
                    out.push_str(&formula[i..end]);
                }
                i = end;
                continue;
            }
        }
        let ch = formula[i..].chars().next().unwrap_or('\0');
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}



/// Shift A1 row references in a formula text by `count` for rows >= start_row_1.
///
/// Quoted (`'My Sheet'!A1`) and unquoted (`Sheet1!A1`) sheet-qualified refs
/// are shifted only when they point at `sheet_name`.  When `unqualified` is
/// true unqualified references are treated as this sheet (a formula on the
/// sheet being inserted into); when false only qualified references to
/// `sheet_name` move (formulas on other sheets / defined names).
///
/// String literals and quoted sheet names are left untouched.
#[must_use]
pub fn shift_formula_rows(
    formula: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
    unqualified: bool,
) -> String {
    if count == 0 {
        return formula.to_owned();
    }
    map_formula_rows(formula, sheet_name, unqualified, &|reference| {
        shift_a1_row_text(reference, start_row_1, count)
    })
}

/// Adjust A1 row references after deleting `count` rows starting at
/// `start_row_1` (1-based).  References below the deleted block move up;
/// references inside the block clamp to the first deleted row (Excel would
/// show `#REF!`, we clamp instead — documented approximation).
#[must_use]
pub fn delete_formula_rows(
    formula: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
    unqualified: bool,
) -> String {
    if count == 0 {
        return formula.to_owned();
    }
    let end_row = start_row_1.saturating_add(count).saturating_sub(1);
    map_formula_rows(formula, sheet_name, unqualified, &|reference| {
        let Some(digit) = reference.find(|c: char| c.is_ascii_digit()) else {
            return reference.to_owned();
        };
        let Ok(row) = reference[digit..].parse::<u32>() else {
            return reference.to_owned();
        };
        let new_row = if row > end_row {
            row.saturating_sub(count)
        } else if row >= start_row_1 {
            start_row_1
        } else {
            row
        };
        format!("{}{new_row}", &reference[..digit])
    })
}

fn shift_formula_elements_for_sheet(
    xml: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
    unqualified: bool,
) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find("<f") {
        let start = cursor + relative;
        let next = xml.as_bytes().get(start + 2).copied();
        if !matches!(next, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            out.push_str(&xml[cursor..start + 2]);
            cursor = start + 2;
            continue;
        }
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let tag = &xml[start..tag_end];
        let mut new_tag = tag.to_owned();
        if let Some(reference) = attribute_value(tag, "ref") {
            let shifted = shift_sqref_rows(reference, start_row_1, count);
            new_tag = upsert_attribute(tag, "ref", &shifted);
        }
        out.push_str(&xml[cursor..start]);
        if tag.ends_with("/>") {
            out.push_str(&new_tag);
            cursor = tag_end;
            continue;
        }
        let Some(close) = xml[tag_end..].find("</f>").map(|offset| tag_end + offset) else {
            out.push_str(&new_tag);
            cursor = tag_end;
            continue;
        };
        out.push_str(&new_tag);
        out.push_str(&shift_formula_rows(
            &xml[tag_end..close],
            sheet_name,
            start_row_1,
            count,
            unqualified,
        ));
        out.push_str("</f>");
        cursor = close + 4;
    }
    out.push_str(&xml[cursor..]);
    out
}

/// Shift qualified references to `sheet_name` inside every `<f>` element of a
/// worksheet XML (used for formulas on *other* sheets).
#[must_use]
pub fn shift_qualified_formula_references(
    xml: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
) -> String {
    shift_formula_elements_for_sheet(xml, sheet_name, start_row_1, count, false)
}

/// Shift qualified references to `sheet_name` inside workbook defined names.
#[must_use]
pub fn shift_defined_names_rows(
    workbook_xml: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
) -> String {
    let mut out = String::with_capacity(workbook_xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = workbook_xml[cursor..].find("<definedName") {
        let start = cursor + relative;
        let Some(tag_end) = workbook_xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        out.push_str(&workbook_xml[cursor..start]);
        if workbook_xml[start..tag_end].ends_with("/>") {
            out.push_str(&workbook_xml[start..tag_end]);
            cursor = tag_end;
            continue;
        }
        let Some(close) = workbook_xml[tag_end..].find("</definedName>").map(|offset| tag_end + offset) else {
            out.push_str(&workbook_xml[start..tag_end]);
            cursor = tag_end;
            continue;
        };
        out.push_str(&workbook_xml[start..tag_end]);
        out.push_str(&shift_formula_rows(
            &workbook_xml[tag_end..close],
            sheet_name,
            start_row_1,
            count,
            false,
        ));
        out.push_str("</definedName>");
        cursor = close + "</definedName>".len();
    }
    out.push_str(&workbook_xml[cursor..]);
    out
}

fn delete_formula_elements_for_sheet(
    xml: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
    unqualified: bool,
) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find("<f") {
        let start = cursor + relative;
        let next = xml.as_bytes().get(start + 2).copied();
        if !matches!(next, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            out.push_str(&xml[cursor..start + 2]);
            cursor = start + 2;
            continue;
        }
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let tag = &xml[start..tag_end];
        let mut new_tag = tag.to_owned();
        if let Some(reference) = attribute_value(tag, "ref") {
            let shifted = delete_sqref_rows(reference, start_row_1, count);
            new_tag = upsert_attribute(tag, "ref", &shifted);
        }
        out.push_str(&xml[cursor..start]);
        if tag.ends_with("/>") {
            out.push_str(&new_tag);
            cursor = tag_end;
            continue;
        }
        let Some(close) = xml[tag_end..].find("</f>").map(|offset| tag_end + offset) else {
            out.push_str(&new_tag);
            cursor = tag_end;
            continue;
        };
        out.push_str(&new_tag);
        out.push_str(&delete_formula_rows(
            &xml[tag_end..close],
            sheet_name,
            start_row_1,
            count,
            unqualified,
        ));
        out.push_str("</f>");
        cursor = close + 4;
    }
    out.push_str(&xml[cursor..]);
    out
}

/// Shift qualified references to `sheet_name` inside every `<f>` element of a
/// worksheet XML (used for formulas on *other* sheets).
#[must_use]
pub fn delete_qualified_formula_references(
    xml: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
) -> String {
    delete_formula_elements_for_sheet(xml, sheet_name, start_row_1, count, false)
}

/// Shift qualified references to `sheet_name` inside workbook defined names.
#[must_use]
pub fn delete_defined_names_rows(
    workbook_xml: &str,
    sheet_name: &str,
    start_row_1: u32,
    count: u32,
) -> String {
    let mut out = String::with_capacity(workbook_xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = workbook_xml[cursor..].find("<definedName") {
        let start = cursor + relative;
        let Some(tag_end) = workbook_xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        out.push_str(&workbook_xml[cursor..start]);
        if workbook_xml[start..tag_end].ends_with("/>") {
            out.push_str(&workbook_xml[start..tag_end]);
            cursor = tag_end;
            continue;
        }
        let Some(close) = workbook_xml[tag_end..].find("</definedName>").map(|offset| tag_end + offset) else {
            out.push_str(&workbook_xml[start..tag_end]);
            cursor = tag_end;
            continue;
        };
        out.push_str(&workbook_xml[start..tag_end]);
        out.push_str(&delete_formula_rows(
            &workbook_xml[tag_end..close],
            sheet_name,
            start_row_1,
            count,
            false,
        ));
        out.push_str("</definedName>");
        cursor = close + "</definedName>".len();
    }
    out.push_str(&workbook_xml[cursor..]);
    out
}

fn shift_attribute_in_tags(
    xml: &str,
    tag: &str,
    attribute: &str,
    start_row_1: u32,
    count: u32,
) -> String {
    let needle = format!("<{tag}");
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find(&needle) {
        let start = cursor + relative;
        let after = xml.as_bytes().get(start + needle.len()).copied();
        if !matches!(after, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            out.push_str(&xml[cursor..start + needle.len()]);
            cursor = start + needle.len();
            continue;
        }
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let open = &xml[start..tag_end];
        out.push_str(&xml[cursor..start]);
        if let Some(value) = attribute_value(open, attribute) {
            let shifted = shift_sqref_rows(value, start_row_1, count);
            out.push_str(&upsert_attribute(open, attribute, &shifted));
        } else {
            out.push_str(open);
        }
        cursor = tag_end;
    }
    out.push_str(&xml[cursor..]);
    out
}

fn shift_text_elements(xml: &str, tag: &str, start_row_1: u32, count: u32) -> String {
    let open_needle = format!("<{tag}>");
    let close_needle = format!("</{tag}>");
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find(&open_needle) {
        let start = cursor + relative;
        let inner_start = start + open_needle.len();
        let Some(close) = xml[inner_start..].find(&close_needle).map(|offset| inner_start + offset) else {
            break;
        };
        out.push_str(&xml[cursor..inner_start]);
        out.push_str(&shift_formula_rows(
            &xml[inner_start..close],
            "",
            start_row_1,
            count,
            true,
        ));
        out.push_str(&close_needle);
        cursor = close + close_needle.len();
    }
    out.push_str(&xml[cursor..]);
    out
}

fn shift_sheet_ranges(xml: &str, start_row_1: u32, count: u32) -> String {
    let mut out = shift_attribute_in_tags(xml, "mergeCell", "ref", start_row_1, count);
    out = shift_attribute_in_tags(&out, "conditionalFormatting", "sqref", start_row_1, count);
    out = shift_attribute_in_tags(&out, "dataValidation", "sqref", start_row_1, count);
    out = shift_attribute_in_tags(&out, "hyperlink", "ref", start_row_1, count);
    out = shift_attribute_in_tags(&out, "autoFilter", "ref", start_row_1, count);
    out = shift_text_elements(&out, "formula", start_row_1, count);
    out = shift_text_elements(&out, "formula1", start_row_1, count);
    out = shift_text_elements(&out, "formula2", start_row_1, count);
    out
}

fn remove_attribute_from_tag(tag: &str, name: &str) -> String {
    let needle = format!(" {name}=\"");
    if let Some(index) = tag.find(&needle) {
        let value_start = index + needle.len();
        let value_end = tag[value_start..]
            .find('"')
            .map(|offset| value_start + offset + 1)
            .unwrap_or(tag.len());
        return format!("{}{}", &tag[..index], &tag[value_end..]);
    }
    tag.to_owned()
}

fn shift_row_block(block: &str, new_row: u32, count: u32, start_row_1: u32, sheet_name: &str) -> String {
    let Some(tag_end) = block.find('>').map(|offset| offset + 1) else {
        return block.to_owned();
    };
    let open = &block[..tag_end];
    let rest = &block[tag_end..];
    let new_open = upsert_attribute(open, "r", &new_row.to_string());

    // Shift every cell reference in the block's content.
    let mut shifted = String::with_capacity(rest.len());
    let mut cursor = 0usize;
    while let Some(relative) = rest[cursor..].find("<c ") {
        let start = cursor + relative;
        let Some(cell_end) = rest[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let cell_open = &rest[start..cell_end];
        shifted.push_str(&rest[cursor..start]);
        if let Some(reference) = attribute_value(cell_open, "r") {
            let moved = shift_a1_row_text(reference, start_row_1, count);
            shifted.push_str(&upsert_attribute(cell_open, "r", &moved));
        } else {
            shifted.push_str(cell_open);
        }
        cursor = cell_end;
    }
    shifted.push_str(&rest[cursor..]);
    let shifted = shift_formula_elements_for_sheet(&shifted, sheet_name, start_row_1, count, true);
    format!("{new_open}{shifted}")
}

fn build_inserted_rows(anchor: Option<&str>, start_row_1: u32, count: u32) -> String {
    let Some(anchor) = anchor else {
        let mut out = String::new();
        for offset in 0..count {
            let _ = write!(out, "<row r=\"{}\"/>", start_row_1 + offset);
        }
        return out;
    };
    let Some(tag_end) = anchor.find('>').map(|offset| offset + 1) else {
        return String::new();
    };
    let open = &anchor[..tag_end];
    let mut attrs = remove_attribute_from_tag(open, "r");
    attrs = remove_attribute_from_tag(&attrs, "spans");
    let attrs = attrs
        .strip_prefix("<row")
        .unwrap_or(&attrs)
        .trim_end_matches('>')
        .trim_end_matches('/')
        .to_owned();

    // Anchor cell formats: column letters + style index.
    let mut cell_styles: Vec<(String, Option<String>)> = Vec::new();
    let body = &anchor[tag_end..];
    let mut cursor = 0usize;
    while let Some(relative) = body[cursor..].find("<c ") {
        let start = cursor + relative;
        let Some(cell_end) = body[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let cell_open = &body[start..cell_end];
        if let Some(reference) = attribute_value(cell_open, "r") {
            let column: String = reference
                .chars()
                .take_while(|c| c.is_ascii_alphabetic())
                .collect();
            cell_styles.push((column, attribute_value(cell_open, "s").map(str::to_owned)));
        }
        cursor = cell_end;
    }

    let mut out = String::new();
    for offset in 0..count {
        let row = start_row_1 + offset;
        let _ = write!(out, "<row r=\"{row}\"{attrs}>");
        for (column, style) in &cell_styles {
            match style {
                Some(style) => {
                    let _ = write!(out, "<c r=\"{column}{row}\" s=\"{style}\"/>");
                }
                None => {
                    let _ = write!(out, "<c r=\"{column}{row}\"/>");
                }
            }
        }
        out.push_str("</row>");
    }
    out
}

/// Excel-compatible Insert Sheet Rows for one worksheet XML.
///
/// Shifts `row`/cell refs at or below `at_row` (0-based), shifts formula
/// references, merge ranges and range attributes (conditional formatting,
/// data validations, hyperlinks, auto filter), copies the anchor row's cell
/// styles and row attributes to the new blank rows, and refreshes `dimension`.
///
/// # Errors
///
/// Returns an error when the worksheet XML is missing `sheetData` or has
/// malformed row markup.
pub fn insert_rows_in_sheet_xml(
    xml: &str,
    at_row: u32,
    count: u32,
    sheet_name: &str,
) -> Result<String> {
    if count == 0 {
        return Ok(xml.to_owned());
    }
    let start_row_1 = at_row.saturating_add(1);
    let Some(open) = xml.find("<sheetData") else {
        return Err(Error::Xlsx("worksheet does not contain sheetData".to_owned()));
    };
    let open_end = xml[open..]
        .find('>')
        .map(|offset| open + offset + 1)
        .ok_or_else(|| Error::Xlsx("malformed sheetData element".to_owned()))?;
    if xml[open..open_end].ends_with("/>") {
        return Ok(xml.to_owned());
    }
    let close = xml[open_end..]
        .find("</sheetData>")
        .map(|offset| open_end + offset)
        .ok_or_else(|| Error::Xlsx("malformed sheetData element".to_owned()))?;
    let inner = &xml[open_end..close];

    let mut blocks: Vec<(usize, usize, u32)> = Vec::new();
    let mut cursor = 0usize;
    while let Some(relative) = inner[cursor..].find("<row") {
        let start = cursor + relative;
        let tag_end = inner[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed row element".to_owned()))?;
        let self_closing = inner[start..tag_end].ends_with("/>");
        let end = if self_closing {
            tag_end
        } else {
            inner[tag_end..]
                .find("</row>")
                .map(|offset| tag_end + offset + 6)
                .ok_or_else(|| Error::Xlsx("malformed row element".to_owned()))?
        };
        let row = attribute_value(&inner[start..tag_end], "r")
            .and_then(|value| value.parse::<u32>().ok())
            .ok_or_else(|| Error::Xlsx("worksheet row is missing r".to_owned()))?;
        blocks.push((start, end, row));
        cursor = end;
    }

    let anchor = blocks
        .iter()
        .find(|(_, _, row)| *row == at_row)
        .map(|(start, end, _)| &inner[*start..*end]);
    let new_rows = build_inserted_rows(anchor, start_row_1, count);

    let mut out_inner = String::with_capacity(inner.len() + new_rows.len());
    let mut cursor = 0usize;
    let mut inserted = false;
    for (start, end, row) in &blocks {
        out_inner.push_str(&inner[cursor..*start]);
        if *row >= start_row_1 {
            if !inserted {
                out_inner.push_str(&new_rows);
                inserted = true;
            }
            out_inner.push_str(&shift_row_block(
                &inner[*start..*end],
                row.saturating_add(count),
                count,
                start_row_1,
                sheet_name,
            ));
        } else {
            out_inner.push_str(&inner[*start..*end]);
        }
        cursor = *end;
    }
    if !inserted {
        out_inner.push_str(&new_rows);
    }
    out_inner.push_str(&inner[cursor..]);

    let mut updated = format!("{}{}{}", &xml[..open_end], out_inner, &xml[close..]);
    updated = shift_sheet_ranges(&updated, start_row_1, count);
    Ok(update_worksheet_dimension(&updated))
}

/// Set frozen panes (top `rows` rows, left `cols` columns) on a worksheet.
///
/// Rewrites the first `<sheetView>`'s `<pane>` element.  `rows == 0 && cols == 0`
/// removes the pane (unfreeze).
///
/// # Errors
///
/// Returns an error when the worksheet has no `<sheetView>` or malformed markup.
pub fn apply_freeze_panes(xml: &str, rows: u32, cols: u32) -> Result<String> {
    let mut text = xml.to_owned();
    for _ in 0..3 {
        let mut search = 0usize;
        let sv_start = loop {
            let Some(relative) = text[search..].find("<sheetView") else {
                return Err(Error::Xlsx("worksheet has no sheetView".to_owned()));
            };
            let candidate = search + relative;
            let next = text.as_bytes().get(candidate + "<sheetView".len()).copied();
            if matches!(next, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
                break candidate;
            }
            search = candidate + "<sheetView".len();
        };
        let open_end = text[sv_start..]
            .find('>')
            .map(|offset| sv_start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed sheetView element".to_owned()))?;
        let open = text[sv_start..open_end].to_owned();
        if open.ends_with("/>") {
            let trimmed = text[sv_start..open_end - 2].to_owned();
            text = format!(
                "{}{}></sheetView>{}",
                &text[..sv_start],
                trimmed,
                &text[open_end..]
            );
            continue;
        }
        let close = text[open_end..]
            .find("</sheetView>")
            .map(|offset| open_end + offset)
            .ok_or_else(|| Error::Xlsx("malformed sheetView element".to_owned()))?;
        let inner = &text[open_end..close];
        // Remove the old pane element (self-closing).
        let mut without_pane = inner.to_owned();
        if let Some(pane_start) = without_pane.find("<pane") {
            if let Some(pane_end) = without_pane[pane_start..].find(">").map(|o| pane_start + o + 1) {
                without_pane = format!("{}{}", &without_pane[..pane_start], &without_pane[pane_end..]);
            }
        }
        if rows == 0 && cols == 0 {
            return Ok(format!(
                "{}{}{}",
                &text[..open_end],
                without_pane,
                &text[close..]
            ));
        }
        let top_left = format!("{}{}", column_name(usize::try_from(cols).unwrap_or(0) + 1), rows + 1);
        let active = match (rows > 0, cols > 0) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            (false, true) => "topRight",
            _ => "",
        };
        let mut pane = String::from("<pane");
        if cols > 0 {
            let _ = write!(pane, " xSplit=\"{cols}\"");
        }
        if rows > 0 {
            let _ = write!(pane, " ySplit=\"{rows}\"");
        }
        let _ = write!(
            pane,
            " topLeftCell=\"{top_left}\" activePane=\"{active}\" state=\"frozen\"/>"
        );
        return Ok(format!(
            "{}{}{}{}",
            &text[..open_end],
            pane,
            without_pane,
            &text[close..]
        ));
    }
    Ok(text)
}

/// Insert or replace attributes on the worksheet's `<pageMargins>` element.
///
/// # Errors
///
/// Returns an error when the element markup is malformed.
pub fn apply_page_margins(xml: &str, attrs: &[(&str, &str)]) -> Result<String> {
    if let Some(start) = xml.find("<pageMargins") {
        let end = xml[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed pageMargins element".to_owned()))?;
        let mut tag = xml[start..end].to_owned();
        for (name, value) in attrs {
            tag = upsert_attribute(&tag, name, value);
        }
        return Ok(format!("{}{}{}", &xml[..start], tag, &xml[end..]));
    }
    let mut tag = String::from("<pageMargins");
    for (name, value) in attrs {
        let _ = write!(tag, " {name}=\"{value}\"");
    }
    tag.push_str("/>");
    let anchor = xml
        .find("<pageSetup")
        .or_else(|| xml.find("<headerFooter"))
        .or_else(|| xml.find("</worksheet>"))
        .ok_or_else(|| Error::Xlsx("worksheet end tag is missing".to_owned()))?;
    Ok(format!("{}{}{}", &xml[..anchor], tag, &xml[anchor..]))
}

/// Insert or replace attributes on the worksheet's `<pageSetup>` element.
///
/// # Errors
///
/// Returns an error when the element markup is malformed.
pub fn apply_page_setup_attrs(xml: &str, attrs: &[(&str, &str)]) -> Result<String> {
    if let Some(start) = xml.find("<pageSetup") {
        let end = xml[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed pageSetup element".to_owned()))?;
        let mut tag = xml[start..end].to_owned();
        for (name, value) in attrs {
            tag = upsert_attribute(&tag, name, value);
        }
        return Ok(format!("{}{}{}", &xml[..start], tag, &xml[end..]));
    }
    let mut tag = String::from("<pageSetup");
    for (name, value) in attrs {
        let _ = write!(tag, " {name}=\"{value}\"");
    }
    tag.push_str("/>");
    let anchor = xml
        .find("<headerFooter")
        .or_else(|| xml.find("<drawing"))
        .or_else(|| xml.find("</worksheet>"))
        .ok_or_else(|| Error::Xlsx("worksheet end tag is missing".to_owned()))?;
    Ok(format!("{}{}{}", &xml[..anchor], tag, &xml[anchor..]))
}

fn set_xml_element_text(xml: &str, tag: &str, escaped_text: &str) -> Option<String> {
    let open = format!("<{tag}");
    let close = format!("</{tag}>");
    let mut search = 0usize;
    loop {
        let relative = xml[search..].find(&open)?;
        let start = search + relative;
        let next = xml.as_bytes().get(start + open.len()).copied();
        if !matches!(next, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            search = start + open.len();
            continue;
        }
        let tag_end = xml[start..].find('>').map(|offset| start + offset + 1)?;
        if xml[start..tag_end].ends_with("/>") {
            let head = xml[start..tag_end].trim_end_matches("/>").to_owned();
            return Some(format!(
                "{}{}>{escaped_text}{close}{}",
                &xml[..start],
                head,
                &xml[tag_end..]
            ));
        }
        let close_at = xml[tag_end..].find(&close).map(|offset| tag_end + offset)?;
        return Some(format!(
            "{}{}{}{}",
            &xml[..tag_end],
            escaped_text,
            &xml[close_at..],
            ""
        ));
    }
}

/// Set header/footer fields such as `oddHeader`, `oddFooter`, `evenHeader` …
/// (values are raw Excel header codes like `&C标题`, XML-escaped here).
///
/// # Errors
///
/// Returns an error when the `<headerFooter>` markup is malformed.
pub fn apply_header_footer(xml: &str, fields: &[(&str, &str)]) -> Result<String> {
    let mut out = xml.to_owned();
    if let Some(start) = out.find("<headerFooter") {
        let end = out[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed headerFooter element".to_owned()))?;
        if out[start..end].ends_with("/>") {
            let expanded = format!(
                "{}{}></headerFooter>{}",
                &out[..start],
                out[start..end].trim_end_matches("/>"),
                &out[end..]
            );
            out = expanded;
        }
        let end = out[start..].find('>').map(|offset| start + offset + 1).unwrap_or(end);
        let close = out[end..]
            .find("</headerFooter>")
            .map(|offset| end + offset)
            .ok_or_else(|| Error::Xlsx("malformed headerFooter element".to_owned()))?;
        let mut block = out[end..close].to_owned();
        for (tag, value) in fields {
            let escaped = escape_xml(value);
            match set_xml_element_text(&block, tag, &escaped) {
                Some(updated) => block = updated,
                None => {
                    let _ = write!(block, "<{tag}>{escaped}</{tag}>");
                }
            }
        }
        return Ok(format!("{}{}{}{}", &out[..end], block, &out[close..], ""));
    }
    let mut block = String::from("<headerFooter>");
    for (tag, value) in fields {
        let _ = write!(block, "<{tag}>{}</{tag}>", escape_xml(value));
    }
    block.push_str("</headerFooter>");
    let anchor = out
        .find("<drawing")
        .or_else(|| out.find("</worksheet>"))
        .ok_or_else(|| Error::Xlsx("worksheet end tag is missing".to_owned()))?;
    Ok(format!("{}{}{}", &out[..anchor], block, &out[anchor..]))
}

/// Turn `A1:R15` into `$A$1:$R$15` (absolute A1 range for print areas).
#[must_use]
pub fn absolutize_a1_range(reference: &str) -> String {
    reference
        .split(',')
        .map(|part| {
            part.split(':')
                .map(|piece| {
                    let piece = piece.trim();
                    if piece.contains('$') {
                        piece.to_owned()
                    } else if let Some(digit) = piece.find(|c: char| c.is_ascii_digit()) {
                        format!("${}${}", &piece[..digit], &piece[digit..])
                    } else {
                        piece.to_owned()
                    }
                })
                .collect::<Vec<_>>()
                .join(":")
        })
        .collect::<Vec<_>>()
        .join(",")
}

/// Adjust the row numbers of a space-separated sqref after deleting rows.
#[must_use]
pub fn delete_sqref_rows(sqref: &str, start_row_1: u32, count: u32) -> String {
    let end_row = start_row_1.saturating_add(count).saturating_sub(1);
    let mut out: Vec<String> = Vec::new();
    for token in sqref.split_whitespace() {
        let mut parts = token.split(':');
        let first = parts.next().unwrap_or("");
        let second = parts.next();
        let parse_row = |reference: &str| -> Option<(usize, u32)> {
            let digit = reference.find(|c: char| c.is_ascii_digit())?;
            reference[digit..].parse::<u32>().ok().map(|row| (digit, row))
        };
        let Some((first_digit, first_row)) = parse_row(first) else {
            out.push(token.to_owned());
            continue;
        };
        let Some((second_digit, second_row)) = second.map(parse_row).unwrap_or(Some((0, first_row))) else {
            out.push(token.to_owned());
            continue;
        };
        let last = second_row;
        let (new_first, new_last) = if last < start_row_1 {
            (first_row, last)
        } else if first_row > end_row {
            (first_row - count, last - count)
        } else {
            let new_first = if first_row < start_row_1 { first_row } else { start_row_1 };
            let new_last = if last > end_row { last - count } else { start_row_1 - 1 };
            if new_last < new_first {
                continue;
            }
            (new_first, new_last)
        };
        match second {
            Some(second_ref) => out.push(format!(
                "{}{}:{}{}",
                &first[..first_digit],
                new_first,
                &second_ref[..second_digit],
                new_last
            )),
            None => out.push(format!("{}{}", &first[..first_digit], new_first)),
        }
    }
    out.join(" ")
}

fn delete_attribute_in_tags(
    xml: &str,
    tag: &str,
    attribute: &str,
    start_row_1: u32,
    count: u32,
) -> String {
    let needle = format!("<{tag}");
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find(&needle) {
        let start = cursor + relative;
        let after = xml.as_bytes().get(start + needle.len()).copied();
        if !matches!(after, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            out.push_str(&xml[cursor..start + needle.len()]);
            cursor = start + needle.len();
            continue;
        }
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let open = &xml[start..tag_end];
        out.push_str(&xml[cursor..start]);
        if let Some(value) = attribute_value(open, attribute) {
            let shifted = delete_sqref_rows(value, start_row_1, count);
            out.push_str(&upsert_attribute(open, attribute, &shifted));
        } else {
            out.push_str(open);
        }
        cursor = tag_end;
    }
    out.push_str(&xml[cursor..]);
    out
}

fn delete_text_elements(xml: &str, tag: &str, start_row_1: u32, count: u32) -> String {
    let open_needle = format!("<{tag}>");
    let close_needle = format!("</{tag}>");
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find(&open_needle) {
        let start = cursor + relative;
        let inner_start = start + open_needle.len();
        let Some(close) = xml[inner_start..].find(&close_needle).map(|offset| inner_start + offset) else {
            break;
        };
        out.push_str(&xml[cursor..inner_start]);
        out.push_str(&delete_formula_rows(
            &xml[inner_start..close],
            "",
            start_row_1,
            count,
            true,
        ));
        out.push_str(&close_needle);
        cursor = close + close_needle.len();
    }
    out.push_str(&xml[cursor..]);
    out
}

fn delete_sheet_ranges(xml: &str, start_row_1: u32, count: u32) -> String {
    let mut out = delete_attribute_in_tags(xml, "mergeCell", "ref", start_row_1, count);
    out = delete_attribute_in_tags(&out, "conditionalFormatting", "sqref", start_row_1, count);
    out = delete_attribute_in_tags(&out, "dataValidation", "sqref", start_row_1, count);
    out = delete_attribute_in_tags(&out, "hyperlink", "ref", start_row_1, count);
    out = delete_attribute_in_tags(&out, "autoFilter", "ref", start_row_1, count);
    out = delete_text_elements(&out, "formula", start_row_1, count);
    out = delete_text_elements(&out, "formula1", start_row_1, count);
    out = delete_text_elements(&out, "formula2", start_row_1, count);
    out
}

fn delete_row_block(block: &str, new_row: u32, start_row_1: u32, count: u32, sheet_name: &str) -> String {
    let Some(tag_end) = block.find('>').map(|offset| offset + 1) else {
        return block.to_owned();
    };
    let open = &block[..tag_end];
    let rest = &block[tag_end..];
    let new_open = upsert_attribute(open, "r", &new_row.to_string());
    let mut shifted = String::with_capacity(rest.len());
    let mut cursor = 0usize;
    while let Some(relative) = rest[cursor..].find("<c ") {
        let start = cursor + relative;
        let Some(cell_end) = rest[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let cell_open = &rest[start..cell_end];
        shifted.push_str(&rest[cursor..start]);
        if let Some(reference) = attribute_value(cell_open, "r") {
            if let Some(digit) = reference.find(|c: char| c.is_ascii_digit()) {
                if let Ok(row) = reference[digit..].parse::<u32>() {
                    let moved = format!("{}{}", &reference[..digit], row.saturating_sub(count));
                    shifted.push_str(&upsert_attribute(cell_open, "r", &moved));
                } else {
                    shifted.push_str(cell_open);
                }
            } else {
                shifted.push_str(cell_open);
            }
        } else {
            shifted.push_str(cell_open);
        }
        cursor = cell_end;
    }
    shifted.push_str(&rest[cursor..]);
    let shifted = delete_formula_elements_for_sheet(&shifted, sheet_name, start_row_1, count, true);
    format!("{new_open}{shifted}")
}

/// Excel-compatible Delete Sheet Rows for one worksheet XML (approximation for
/// references pointing *inside* the deleted block: they clamp to the first
/// deleted row instead of becoming `#REF!`).
///
/// # Errors
///
/// Returns an error when the worksheet XML is missing `sheetData` or has
/// malformed row markup.
pub fn delete_rows_in_sheet_xml(
    xml: &str,
    at_row: u32,
    count: u32,
    sheet_name: &str,
) -> Result<String> {
    if count == 0 {
        return Ok(xml.to_owned());
    }
    let start_row_1 = at_row.saturating_add(1);
    let end_row = start_row_1.saturating_add(count).saturating_sub(1);
    let Some(open) = xml.find("<sheetData") else {
        return Err(Error::Xlsx("worksheet does not contain sheetData".to_owned()));
    };
    let open_end = xml[open..]
        .find('>')
        .map(|offset| open + offset + 1)
        .ok_or_else(|| Error::Xlsx("malformed sheetData element".to_owned()))?;
    if xml[open..open_end].ends_with("/>") {
        return Ok(xml.to_owned());
    }
    let close = xml[open_end..]
        .find("</sheetData>")
        .map(|offset| open_end + offset)
        .ok_or_else(|| Error::Xlsx("malformed sheetData element".to_owned()))?;
    let inner = &xml[open_end..close];

    let mut blocks: Vec<(usize, usize, u32)> = Vec::new();
    let mut cursor = 0usize;
    while let Some(relative) = inner[cursor..].find("<row") {
        let start = cursor + relative;
        let tag_end = inner[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed row element".to_owned()))?;
        let self_closing = inner[start..tag_end].ends_with("/>");
        let end = if self_closing {
            tag_end
        } else {
            inner[tag_end..]
                .find("</row>")
                .map(|offset| tag_end + offset + 6)
                .ok_or_else(|| Error::Xlsx("malformed row element".to_owned()))?
        };
        let row = attribute_value(&inner[start..tag_end], "r")
            .and_then(|value| value.parse::<u32>().ok())
            .ok_or_else(|| Error::Xlsx("worksheet row is missing r".to_owned()))?;
        blocks.push((start, end, row));
        cursor = end;
    }

    let mut out_inner = String::with_capacity(inner.len());
    let mut cursor = 0usize;
    for (start, end, row) in &blocks {
        out_inner.push_str(&inner[cursor..*start]);
        if *row < start_row_1 {
            out_inner.push_str(&inner[*start..*end]);
        } else if *row <= end_row {
            // deleted
        } else {
            out_inner.push_str(&delete_row_block(
                &inner[*start..*end],
                row.saturating_sub(count),
                start_row_1,
                count,
                sheet_name,
            ));
        }
        cursor = *end;
    }
    out_inner.push_str(&inner[cursor..]);

    let mut updated = format!("{}{}{}", &xml[..open_end], out_inner, &xml[close..]);
    updated = delete_sheet_ranges(&updated, start_row_1, count);
    Ok(update_worksheet_dimension(&updated))
}

fn column_from_letters(letters: &str) -> Option<u32> {
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    let mut column = 0u32;
    for byte in letters.bytes() {
        column = column
            .checked_mul(26)?
            .checked_add(u32::from(byte.to_ascii_uppercase() - b'A' + 1))?;
    }
    Some(column)
}

/// Shift the column letters of a plain A1 reference (`A5`, `$AB$5`).
#[must_use]
pub fn shift_a1_col_text(reference: &str, start_col_1: u32, count: u32) -> String {
    let bytes = reference.as_bytes();
    let mut j = 0usize;
    if j < bytes.len() && bytes[j] == b'$' {
        j += 1;
    }
    let letters_start = j;
    while j < bytes.len() && bytes[j].is_ascii_alphabetic() {
        j += 1;
    }
    let Some(column) = column_from_letters(&reference[letters_start..j]) else {
        return reference.to_owned();
    };
    if column < start_col_1 {
        return reference.to_owned();
    }
    let new_name = column_name(usize::try_from(column + count).unwrap_or(0));
    format!("{}{}{}", &reference[..letters_start], new_name, &reference[j..])
}

/// Shift the column letters of every A1 range in a sqref.
#[must_use]
pub fn shift_sqref_cols(sqref: &str, start_col_1: u32, count: u32) -> String {
    sqref
        .split_whitespace()
        .map(|token| {
            let mut parts = token.split(':');
            let first = parts.next().unwrap_or("");
            let first_shifted = shift_a1_col_text(first, start_col_1, count);
            match parts.next() {
                Some(second) => format!(
                    "{first_shifted}:{}",
                    shift_a1_col_text(second, start_col_1, count)
                ),
                None => first_shifted,
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}

/// Shift A1 column references in a formula text by `count` for columns >= start_col_1.
#[must_use]
pub fn shift_formula_cols(
    formula: &str,
    sheet_name: &str,
    start_col_1: u32,
    count: u32,
    unqualified: bool,
) -> String {
    if count == 0 {
        return formula.to_owned();
    }
    map_formula_rows(formula, sheet_name, unqualified, &|reference| {
        shift_a1_col_text(reference, start_col_1, count)
    })
}

fn shift_formula_elements_cols(
    xml: &str,
    sheet_name: &str,
    start_col_1: u32,
    count: u32,
    unqualified: bool,
) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find("<f") {
        let start = cursor + relative;
        let next = xml.as_bytes().get(start + 2).copied();
        if !matches!(next, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            out.push_str(&xml[cursor..start + 2]);
            cursor = start + 2;
            continue;
        }
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let tag = &xml[start..tag_end];
        let mut new_tag = tag.to_owned();
        if let Some(reference) = attribute_value(tag, "ref") {
            let shifted = shift_sqref_cols(reference, start_col_1, count);
            new_tag = upsert_attribute(tag, "ref", &shifted);
        }
        out.push_str(&xml[cursor..start]);
        if tag.ends_with("/>") {
            out.push_str(&new_tag);
            cursor = tag_end;
            continue;
        }
        let Some(close) = xml[tag_end..].find("</f>").map(|offset| tag_end + offset) else {
            out.push_str(&new_tag);
            cursor = tag_end;
            continue;
        };
        out.push_str(&new_tag);
        out.push_str(&shift_formula_cols(
            &xml[tag_end..close],
            sheet_name,
            start_col_1,
            count,
            unqualified,
        ));
        out.push_str("</f>");
        cursor = close + 4;
    }
    out.push_str(&xml[cursor..]);
    out
}

fn shift_attribute_in_tags_cols(xml: &str, tag: &str, attribute: &str, start_col_1: u32, count: u32) -> String {
    let needle = format!("<{tag}");
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find(&needle) {
        let start = cursor + relative;
        let after = xml.as_bytes().get(start + needle.len()).copied();
        if !matches!(after, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            out.push_str(&xml[cursor..start + needle.len()]);
            cursor = start + needle.len();
            continue;
        }
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let open = &xml[start..tag_end];
        out.push_str(&xml[cursor..start]);
        if let Some(value) = attribute_value(open, attribute) {
            let shifted = shift_sqref_cols(value, start_col_1, count);
            out.push_str(&upsert_attribute(open, attribute, &shifted));
        } else {
            out.push_str(open);
        }
        cursor = tag_end;
    }
    out.push_str(&xml[cursor..]);
    out
}

fn shift_sheet_ranges_cols(xml: &str, start_col_1: u32, count: u32) -> String {
    let mut out = shift_attribute_in_tags_cols(xml, "mergeCell", "ref", start_col_1, count);
    out = shift_attribute_in_tags_cols(&out, "conditionalFormatting", "sqref", start_col_1, count);
    out = shift_attribute_in_tags_cols(&out, "dataValidation", "sqref", start_col_1, count);
    out = shift_attribute_in_tags_cols(&out, "hyperlink", "ref", start_col_1, count);
    out = shift_attribute_in_tags_cols(&out, "autoFilter", "ref", start_col_1, count);
    out
}

fn shift_row_block_cols(block: &str, start_col_1: u32, count: u32, sheet_name: &str) -> String {
    let Some(tag_end) = block.find('>').map(|offset| offset + 1) else {
        return block.to_owned();
    };
    let open = &block[..tag_end];
    let rest = &block[tag_end..];
    let row_number = attribute_value(open, "r").unwrap_or("0").to_owned();

    // Collect cell elements in order.
    let mut cells: Vec<String> = Vec::new();
    let mut cursor = 0usize;
    while let Some(relative) = rest[cursor..].find("<c ") {
        let start = cursor + relative;
        let Some(cell_open_end) = rest[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let cell_open = &rest[start..cell_open_end];
        let self_closing = cell_open.ends_with("/>");
        let end = if self_closing {
            cell_open_end
        } else if let Some(close) = rest[cell_open_end..].find("</c>").map(|offset| cell_open_end + offset + 4) {
            close
        } else {
            cell_open_end
        };
        cells.push(rest[start..end].to_owned());
        cursor = end;
    }

    // Anchor style: cell at the column just left of the insertion point.
    let anchor_style = if start_col_1 > 1 {
        cells.iter().find_map(|cell| {
            let r = attribute_value(cell, "r")?;
            let digit = r.find(|c: char| c.is_ascii_digit())?;
            let column = column_from_letters(&r[..digit])?;
            if column + 1 == start_col_1 {
                attribute_value(cell, "s").map(str::to_owned)
            } else {
                None
            }
        })
    } else {
        None
    };

    let mut shifted_cells: Vec<String> = Vec::new();
    for cell in &cells {
        let cell_open_end = cell.find('>').map(|o| o + 1).unwrap_or(cell.len());
        let cell_open = &cell[..cell_open_end];
        if let Some(reference) = attribute_value(cell_open, "r") {
            let shifted = shift_a1_col_text(reference, start_col_1, count);
            let new_open = upsert_attribute(cell_open, "r", &shifted);
            shifted_cells.push(format!("{new_open}{}", &cell[cell_open_end..]));
        } else {
            shifted_cells.push(cell.clone());
        }
    }
    for offset in 0..count {
        let new_column = start_col_1 + offset;
        let name = column_name(usize::try_from(new_column).unwrap_or(0));
        let reference = format!("{name}{row_number}");
        match &anchor_style {
            Some(style) => shifted_cells.push(format!("<c r=\"{reference}\" s=\"{style}\"/>")),
            None => shifted_cells.push(format!("<c r=\"{reference}\"/>")),
        }
    }
    // Sort cells by column (stable) and rebuild.
    shifted_cells.sort_by_key(|cell| {
        attribute_value(cell, "r")
            .and_then(|reference| {
                let digit = reference.find(|c: char| c.is_ascii_digit())?;
                column_from_letters(&reference[..digit])
            })
            .unwrap_or(0)
    });
    let mut content = String::new();
    for cell in shifted_cells {
        content.push_str(&cell);
    }
    let content = shift_formula_elements_cols(&content, sheet_name, start_col_1, count, true);
    format!("{open}{content}</row>")
}

/// Excel-compatible Insert Sheet Columns for one worksheet XML.
///
/// # Errors
///
/// Returns an error when the worksheet XML is missing `sheetData` or has
/// malformed row markup.
pub fn insert_cols_in_sheet_xml(
    xml: &str,
    at_col: u32,
    count: u32,
    sheet_name: &str,
) -> Result<String> {
    if count == 0 {
        return Ok(xml.to_owned());
    }
    let start_col_1 = at_col.saturating_add(1);
    let Some(open) = xml.find("<sheetData") else {
        return Err(Error::Xlsx("worksheet does not contain sheetData".to_owned()));
    };
    let open_end = xml[open..]
        .find('>')
        .map(|offset| open + offset + 1)
        .ok_or_else(|| Error::Xlsx("malformed sheetData element".to_owned()))?;
    if xml[open..open_end].ends_with("/>") {
        return Ok(xml.to_owned());
    }
    let close = xml[open_end..]
        .find("</sheetData>")
        .map(|offset| open_end + offset)
        .ok_or_else(|| Error::Xlsx("malformed sheetData element".to_owned()))?;
    let inner = &xml[open_end..close];

    let mut out_inner = String::with_capacity(inner.len());
    let mut cursor = 0usize;
    while let Some(relative) = inner[cursor..].find("<row") {
        let start = cursor + relative;
        out_inner.push_str(&inner[cursor..start]);
        let tag_end = inner[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed row element".to_owned()))?;
        let self_closing = inner[start..tag_end].ends_with("/>");
        let end = if self_closing {
            tag_end
        } else {
            inner[tag_end..]
                .find("</row>")
                .map(|offset| tag_end + offset + 6)
                .ok_or_else(|| Error::Xlsx("malformed row element".to_owned()))?
        };
        if self_closing {
            out_inner.push_str(&inner[start..end]);
        } else {
            out_inner.push_str(&shift_row_block_cols(&inner[start..end], start_col_1, count, sheet_name));
        }
        cursor = end;
    }
    out_inner.push_str(&inner[cursor..]);

    let mut updated = format!("{}{}{}", &xml[..open_end], out_inner, &xml[close..]);
    updated = shift_cols_block(&updated, start_col_1, count);
    updated = shift_sheet_ranges_cols(&updated, start_col_1, count);
    Ok(update_worksheet_dimension(&updated))
}

fn shift_cols_block(xml: &str, start_col_1: u32, count: u32) -> String {
    let Some(start) = xml.find("<cols") else {
        return xml.to_owned();
    };
    let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
        return xml.to_owned();
    };
    if xml[start..tag_end].ends_with("/>") {
        return xml.to_owned();
    }
    let Some(close) = xml[tag_end..].find("</cols>").map(|offset| tag_end + offset) else {
        return xml.to_owned();
    };
    let inner = &xml[tag_end..close];
    let mut elements: Vec<String> = Vec::new();
    let mut cursor = 0usize;
    while let Some(relative) = inner[cursor..].find("<col ") {
        let element_start = cursor + relative;
        let Some(element_end) = inner[element_start..].find('>').map(|offset| element_start + offset + 1) else {
            break;
        };
        elements.push(inner[element_start..element_end].to_owned());
        cursor = element_end;
    }
    let parse_bound = |element: &str, name: &str| -> Option<u32> {
        attribute_value(element, name)?.parse::<u32>().ok()
    };
    let anchor = if start_col_1 > 1 {
        elements.iter().find(|element| {
            match (parse_bound(element, "min"), parse_bound(element, "max")) {
                (Some(min), Some(max)) => min <= start_col_1 - 1 && start_col_1 - 1 <= max,
                _ => false,
            }
        }).cloned()
    } else { None };

    let mut shifted: Vec<String> = Vec::new();
    for element in &elements {
        let (Some(min), Some(max)) = (parse_bound(element, "min"), parse_bound(element, "max")) else {
            shifted.push(element.clone());
            continue;
        };
        let (new_min, new_max) = if min >= start_col_1 {
            (min + count, max + count)
        } else if max >= start_col_1 {
            (min, max + count)
        } else {
            (min, max)
        };
        let mut new_element = upsert_attribute(element, "min", &new_min.to_string());
        new_element = upsert_attribute(&new_element, "max", &new_max.to_string());
        shifted.push(new_element);
    }
    if let Some(anchor) = anchor {
        for offset in 0..count {
            let new_col = start_col_1 + offset;
            let mut new_element = upsert_attribute(&anchor, "min", &new_col.to_string());
            new_element = upsert_attribute(&new_element, "max", &new_col.to_string());
            shifted.push(new_element);
        }
    }
    shifted.sort_by_key(|element| parse_bound(element, "min").unwrap_or(0));
    format!("{}{}{}{}", &xml[..tag_end], shifted.join(""), &xml[close..], "")
}

/// Shift qualified references to `sheet_name` inside every `<f>` element for
/// column insertion.
#[must_use]
pub fn shift_qualified_formula_references_cols(
    xml: &str,
    sheet_name: &str,
    start_col_1: u32,
    count: u32,
) -> String {
    shift_formula_elements_cols(xml, sheet_name, start_col_1, count, false)
}

/// Shift qualified references to `sheet_name` inside workbook defined names for
/// column insertion.
#[must_use]
pub fn shift_defined_names_cols(
    workbook_xml: &str,
    sheet_name: &str,
    start_col_1: u32,
    count: u32,
) -> String {
    let mut out = String::with_capacity(workbook_xml.len());
    let mut cursor = 0usize;
    while let Some(relative) = workbook_xml[cursor..].find("<definedName") {
        let start = cursor + relative;
        let Some(tag_end) = workbook_xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        out.push_str(&workbook_xml[cursor..start]);
        if workbook_xml[start..tag_end].ends_with("/>") {
            out.push_str(&workbook_xml[start..tag_end]);
            cursor = tag_end;
            continue;
        }
        let Some(close) = workbook_xml[tag_end..].find("</definedName>").map(|offset| tag_end + offset) else {
            out.push_str(&workbook_xml[start..tag_end]);
            cursor = tag_end;
            continue;
        };
        out.push_str(&workbook_xml[start..tag_end]);
        out.push_str(&shift_formula_cols(
            &workbook_xml[tag_end..close],
            sheet_name,
            start_col_1,
            count,
            false,
        ));
        out.push_str("</definedName>");
        cursor = close + "</definedName>".len();
    }
    out.push_str(&workbook_xml[cursor..]);
    out
}

/// Declarative data-validation rule for one sqref.
#[derive(Debug, Clone, Default)]
pub struct DataValidationSpec {
    /// Rule type: list / whole / decimal / textLength / date / time / custom.
    pub kind: String,
    /// Comparison operator (between, greaterThan …).
    pub operator: Option<String>,
    /// First formula (for list: quoted list text or range).
    pub formula1: Option<String>,
    /// Second formula (between).
    pub formula2: Option<String>,
    /// Allow blank.
    pub allow_blank: bool,
    /// Show error message.
    pub show_error_message: bool,
    /// Error title.
    pub error_title: Option<String>,
    /// Error message text.
    pub error: Option<String>,
    /// Show input message.
    pub show_input_message: bool,
    /// Input prompt title.
    pub prompt_title: Option<String>,
    /// Input prompt text.
    pub prompt: Option<String>,
}

impl DataValidationSpec {
    /// Render the `<dataValidation>` element.
    #[must_use]
    pub fn element(&self, sqref: &str) -> String {
        let mut tag = format!("<dataValidation type=\"{}\"", escape_xml(&self.kind));
        if let Some(operator) = &self.operator {
            let _ = write!(tag, " operator=\"{}\"", escape_xml(operator));
        }
        if self.allow_blank {
            tag.push_str(" allowBlank=\"1\"");
        }
        tag.push_str(if self.show_error_message { " showErrorMessage=\"1\"" } else { " showErrorMessage=\"0\"" });
        tag.push_str(if self.show_input_message { " showInputMessage=\"1\"" } else { " showInputMessage=\"0\"" });
        if let Some(title) = &self.error_title {
            let _ = write!(tag, " errorTitle=\"{}\"", escape_xml(title));
        }
        if let Some(error) = &self.error {
            let _ = write!(tag, " error=\"{}\"", escape_xml(error));
        }
        if let Some(title) = &self.prompt_title {
            let _ = write!(tag, " promptTitle=\"{}\"", escape_xml(title));
        }
        if let Some(prompt) = &self.prompt {
            let _ = write!(tag, " prompt=\"{}\"", escape_xml(prompt));
        }
        let _ = write!(tag, " sqref=\"{}\">", escape_xml(sqref));
        if let Some(formula1) = &self.formula1 {
            let _ = write!(tag, "<formula1>{}</formula1>", escape_xml(formula1));
        }
        if let Some(formula2) = &self.formula2 {
            let _ = write!(tag, "<formula2>{}</formula2>", escape_xml(formula2));
        }
        tag.push_str("</dataValidation>");
        tag
    }
}

/// Declarative conditional-format rule for one sqref.
#[derive(Debug, Clone, Default)]
pub struct ConditionalFormatSpec {
    /// Rule type (cellIs, expression …).
    pub kind: String,
    /// Operator for cellIs.
    pub operator: Option<String>,
    /// Rule formula(s).
    pub formulas: Vec<String>,
    /// Differential style fill colour (ARGB/RGB).
    pub fill_color: Option<String>,
    /// Differential style font colour.
    pub font_color: Option<String>,
    /// Differential style bold.
    pub bold: bool,
}

fn insert_before_worksheet_anchor(xml: &str, block: &str, anchors: &[&str]) -> Result<String> {
    let mut best: Option<usize> = None;
    for anchor in anchors {
        if let Some(position) = xml.find(anchor) {
            best = Some(match best {
                Some(current) => current.min(position),
                None => position,
            });
        }
    }
    let at = best.unwrap_or(xml.len());
    Ok(format!("{}{}{}", &xml[..at], block, &xml[at..]))
}

/// Append a `<dataValidation>` element to the worksheet's `<dataValidations>`
/// container (creating it in schema position when missing) and fix `count`.
///
/// # Errors
///
/// Returns an error when the dataValidations markup is malformed.
pub fn append_data_validation(xml: &str, element: &str) -> Result<String> {
    if let Some(start) = xml.find("<dataValidations") {
        let tag_end = xml[start..]
            .find('>')
            .map(|offset| start + offset + 1)
            .ok_or_else(|| Error::Xlsx("malformed dataValidations element".to_owned()))?;
        if xml[start..tag_end].ends_with("/>") {
            let head = format!("{}>", xml[start..tag_end].trim_end_matches("/>"));
            let block = format!("{head}{element}</dataValidations>");
            return Ok(format!("{}{}{}", &xml[..start], block, &xml[tag_end..]));
        }
        let close = xml[tag_end..]
            .find("</dataValidations>")
            .map(|offset| tag_end + offset)
            .ok_or_else(|| Error::Xlsx("malformed dataValidations element".to_owned()))?;
        let mut updated = format!("{}{}{}", &xml[..close], element, &xml[close..]);
        let count = updated[start..].matches("<dataValidation ").count();
        let opening = &updated[start..tag_end];
        let new_opening = upsert_attribute(opening, "count", &count.to_string());
        updated.replace_range(start..tag_end, &new_opening);
        return Ok(updated);
    }
    let block = format!("<dataValidations count=\"1\">{element}</dataValidations>");
    insert_before_worksheet_anchor(
        xml,
        &block,
        &[
            "<hyperlinks", "<printOptions", "<pageMargins", "<pageSetup", "<headerFooter",
            "<drawing", "<legacyDrawing", "<extLst", "</worksheet>",
        ],
    )
}

/// Append a `<conditionalFormatting>` block (one rule) to worksheet XML.
///
/// # Errors
///
/// Returns an error when the worksheet markup is malformed.
pub fn append_conditional_formatting(
    xml: &str,
    sqref: &str,
    rule_kind: &str,
    operator: Option<&str>,
    formulas: &[String],
    dxf_id: Option<u32>,
) -> Result<String> {
    let mut priority = 1u32;
    let mut search = 0usize;
    while let Some(relative) = xml[search..].find("<cfRule") {
        let start = search + relative;
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        if let Some(value) = attribute_value(&xml[start..tag_end], "priority")
            .and_then(|value| value.parse::<u32>().ok())
        {
            priority = priority.max(value + 1);
        }
        search = tag_end;
    }
    let mut rule = format!("<cfRule type=\"{}\"", escape_xml(rule_kind));
    if let Some(dxf_id) = dxf_id {
        let _ = write!(rule, " dxfId=\"{dxf_id}\"");
    }
    let _ = write!(rule, " priority=\"{priority}\"");
    if let Some(operator) = operator {
        let _ = write!(rule, " operator=\"{}\"", escape_xml(operator));
    }
    rule.push('>');
    for formula in formulas {
        let _ = write!(rule, "<formula>{}</formula>", escape_xml(formula));
    }
    rule.push_str("</cfRule>");
    let block = format!(
        "<conditionalFormatting sqref=\"{}\">{rule}</conditionalFormatting>",
        escape_xml(sqref)
    );
    insert_before_worksheet_anchor(
        xml,
        &block,
        &[
            "<dataValidations", "<hyperlinks", "<printOptions", "<pageMargins",
            "<pageSetup", "<headerFooter", "<drawing", "<legacyDrawing", "<extLst",
            "</worksheet>",
        ],
    )
}

/// Return `(ref, formula)` for every array-formula group (`<f t="array" ref="…">`).
#[must_use]
pub fn array_formula_groups(xml: &str) -> Vec<(String, String)> {
    let mut groups = Vec::new();
    let mut cursor = 0usize;
    while let Some(relative) = xml[cursor..].find("<f") {
        let start = cursor + relative;
        let next = xml.as_bytes().get(start + 2).copied();
        if !matches!(next, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            cursor = start + 2;
            continue;
        }
        let Some(tag_end) = xml[start..].find('>').map(|offset| start + offset + 1) else {
            break;
        };
        let tag = &xml[start..tag_end];
        if attribute_value(tag, "t") == Some("array") {
            let reference = attribute_value(tag, "ref").unwrap_or("").to_owned();
            let text = if tag.ends_with("/>") {
                String::new()
            } else {
                xml[tag_end..]
                    .find("</f>")
                    .map(|offset| xml[tag_end..tag_end + offset].to_owned())
                    .unwrap_or_default()
            };
            groups.push((reference, text));
        }
        cursor = tag_end;
    }
    groups
}

/// Turn the `<f>` element inside `cell_ref` into an array formula with `sqref`.
///
/// # Errors
///
/// Returns an error when the cell or its formula element cannot be found.
pub fn mark_array_formula(xml: &str, cell_ref: &str, sqref: &str) -> Result<String> {
    for (start, end, cell) in all_cells(xml) {
        if attribute_value(cell, "r") == Some(cell_ref) {
            let Some(fstart) = cell.find("<f") else {
                return Err(Error::Xlsx(format!("cell {cell_ref} has no formula element")));
            };
            let Some(ftag_end) = cell[fstart..].find('>').map(|offset| fstart + offset + 1) else {
                return Err(Error::Xlsx("malformed formula element".to_owned()));
            };
            let ftag = &cell[fstart..ftag_end];
            let mut new_tag = if ftag.ends_with("/>") {
                format!("{}>", ftag.trim_end_matches("/>").trim_end())
            } else {
                ftag.to_owned()
            };
            new_tag = upsert_attribute(&new_tag, "t", "array");
            new_tag = upsert_attribute(&new_tag, "ref", sqref);
            let new_cell = format!("{}{}{}", &cell[..fstart], new_tag, &cell[ftag_end..]);
            return Ok(format!("{}{}{}", &xml[..start], new_cell, &xml[end..]));
        }
    }
    Err(Error::Xlsx(format!("cell {cell_ref} not found")))
}

#[cfg(test)]
mod tcv_trm_tests {
    use super::*;

    // ── render_cell 覆盖 ──────────────────────────────────────────────

    #[test]
    fn render_cell_empty() {
        let cell = render_cell("A1", &TemplateCellValue::Empty, None);
        assert_eq!(cell, "<c r=\"A1\"></c>");
    }

    #[test]
    fn render_cell_text() {
        let cell = render_cell("B2", &TemplateCellValue::Text("hello".into()), Some(1));
        assert!(cell.contains("t=\"inlineStr\""));
        assert!(cell.contains("s=\"1\""));
        assert!(cell.contains("hello"));
    }

    #[test]
    fn render_cell_text_escapes_special_chars() {
        let cell = render_cell("A1", &TemplateCellValue::Text("<>&\"'".into()), None);
        assert!(cell.contains("&lt;&gt;&amp;&quot;&apos;"));
    }

    #[test]
    fn render_cell_bool_true() {
        let cell = render_cell("A1", &TemplateCellValue::Bool(true), None);
        assert!(cell.contains("t=\"b\""));
        assert!(cell.contains("<v>1</v>"));
    }

    #[test]
    fn render_cell_bool_false() {
        let cell = render_cell("A1", &TemplateCellValue::Bool(false), None);
        assert!(cell.contains("<v>0</v>"));
    }

    #[test]
    fn render_cell_number() {
        let cell = render_cell("A1", &TemplateCellValue::Number("42.5".into()), None);
        assert!(cell.contains("<v>42.5</v>"));
    }

    #[test]
    fn render_cell_date() {
        let cell = render_cell("A1", &TemplateCellValue::Date("2024-01-01".into()), None);
        assert!(cell.contains("t=\"d\""));
        assert!(cell.contains("2024-01-01"));
    }

    #[test]
    fn render_cell_formula() {
        let cell = render_cell("A1", &TemplateCellValue::Formula("SUM(A1:A10)".into()), None);
        assert!(cell.contains("<f>SUM(A1:A10)</f>"));
    }

    #[test]
    fn render_cell_formula_escapes() {
        let cell = render_cell("A1", &TemplateCellValue::Formula("IF(A1>0,\"yes\",\"no\")".into()), None);
        assert!(cell.contains("&gt;"));
    }

    #[test]
    fn render_cell_error() {
        let cell = render_cell("A1", &TemplateCellValue::Error("#VALUE!".into()), None);
        assert!(cell.contains("t=\"e\""));
        assert!(cell.contains("#VALUE!"));
    }

    #[test]
    fn render_cell_rich_text() {
        use crate::xlsx::template_xml::TemplateRichText;
        let rt = TemplateRichText::plain("rich");
        let cell = render_cell("A1", &TemplateCellValue::RichText(rt), None);
        assert!(cell.contains("t=\"inlineStr\""));
        assert!(cell.contains("rich"));
    }

    #[test]
    fn render_cell_with_style() {
        let cell = render_cell("A1", &TemplateCellValue::Number("1".into()), Some(5));
        assert!(cell.contains("s=\"5\""));
    }

    // ── set_cell_value 覆盖 ───────────────────────────────────────────

    #[test]
    fn set_cell_value_updates_existing_cell() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>old</v></c></row></sheetData></worksheet>"#;
        let result = set_cell_value(xml, 0, 0, &TemplateCellValue::Number("new".into())).unwrap();
        assert!(result.contains("new"));
        assert!(!result.contains("old"));
    }

    #[test]
    fn set_cell_value_adds_to_existing_row() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
        let result = set_cell_value(xml, 0, 1, &TemplateCellValue::Number("2".into())).unwrap();
        assert!(result.contains("B1"));
        assert!(result.contains("<v>2</v>"));
    }

    #[test]
    fn set_cell_value_creates_new_row_and_cell() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
        let result = set_cell_value(xml, 5, 0, &TemplateCellValue::Text("new".into())).unwrap();
        assert!(result.contains("A6"));
    }

    #[test]
    fn set_cell_value_for_empty_sheet_data() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1"/><sheetData/></worksheet>"#;
        let result = set_cell_value(xml, 0, 0, &TemplateCellValue::Number("1".into())).unwrap();
        assert!(result.contains("A1"));
    }

    // ── apply_sheet_protection 覆盖 ───────────────────────────────────

    #[test]
    fn apply_sheet_protection_inserts_new() {
        let xml = r#"<?xml version="1.0"?><worksheet><sheetData/></worksheet>"#;
        let result = apply_sheet_protection(xml, "pass").unwrap();
        assert!(result.contains("sheetProtection"));
        assert!(result.contains("password="));
    }

    #[test]
    fn apply_sheet_protection_replaces_existing() {
        let xml = r#"<?xml version="1.0"?><worksheet><sheetProtection password="0000" sheet="1" objects="1" scenarios="1"/><sheetData/></worksheet>"#;
        let result = apply_sheet_protection(xml, "newpass").unwrap();
        assert!(result.contains("sheetProtection"));
        // 不应包含旧密码
        let count = result.matches("sheetProtection").count();
        assert_eq!(count, 1);
    }

    #[test]
    fn apply_sheet_protection_inserts_before_worksheet_end_without_sheet_data() {
        let xml = "<?xml version=\"1.0\"?><worksheet></worksheet>";
        let result = apply_sheet_protection(xml, "pass").unwrap();
        assert!(result.contains("sheetProtection"));
    }

    // ── cell_style_index 覆盖 ─────────────────────────────────────────

    #[test]
    fn cell_style_index_finds_style() {
        let xml = r#"<row><c r="A1" s="3"><v>1</v></c></row>"#;
        assert_eq!(cell_style_index(xml, "A1"), Some(3));
    }

    #[test]
    fn cell_style_index_returns_none_for_missing() {
        let xml = r#"<row><c r="A1"><v>1</v></c></row>"#;
        assert_eq!(cell_style_index(xml, "A1"), None);
    }

    #[test]
    fn cell_style_index_returns_none_for_missing_cell() {
        let xml = r#"<row><c r="A1" s="3"><v>1</v></c></row>"#;
        assert_eq!(cell_style_index(xml, "B1"), None);
    }

    // ── worksheet_max_row 覆盖 ────────────────────────────────────────

    #[test]
    fn worksheet_max_row_finds_max() {
        let xml = r#"<sheetData><row r="1"/><row r="5"/><row r="3"/></sheetData>"#;
        assert_eq!(worksheet_max_row(xml), 5);
    }

    #[test]
    fn worksheet_max_row_returns_zero_for_empty() {
        assert_eq!(worksheet_max_row("<sheetData/>"), 0);
    }

    // ── column_name 覆盖 ──────────────────────────────────────────────

    #[test]
    fn column_name_single_letter() {
        assert_eq!(column_name(1), "A");
        assert_eq!(column_name(26), "Z");
    }

    #[test]
    fn column_name_multi_letter() {
        assert_eq!(column_name(27), "AA");
        assert_eq!(column_name(28), "AB");
    }

    #[test]
    fn column_name_empty_for_zero() {
        assert_eq!(column_name(0), "");
    }

    // ── escape_xml 覆盖 ───────────────────────────────────────────────

    #[test]
    fn escape_xml_all_special_chars() {
        assert_eq!(escape_xml("<>&\"'"), "&lt;&gt;&amp;&quot;&apos;");
    }

    #[test]
    fn escape_xml_no_special_chars() {
        assert_eq!(escape_xml("hello world"), "hello world");
    }

    // ── expand_self_closing_sheet_data 覆盖 ───────────────────────────

    #[test]
    fn expand_self_closing_sheet_data_expands() {
        let xml = "<worksheet><sheetData/></worksheet>";
        let result = expand_self_closing_sheet_data(xml).unwrap();
        assert!(result.contains("</sheetData>"));
    }

    #[test]
    fn expand_self_closing_sheet_data_noop_if_already_open() {
        let xml = "<worksheet><sheetData><row/></sheetData></worksheet>";
        let result = expand_self_closing_sheet_data(xml).unwrap();
        assert_eq!(result, xml);
    }

    #[test]
    fn expand_self_closing_sheet_data_error_for_missing() {
        let result = expand_self_closing_sheet_data("<worksheet/>");
        assert!(result.is_err());
    }

    // ── update_worksheet_dimension 覆盖 ───────────────────────────────

    #[test]
    fn update_worksheet_dimension_updates_ref() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"><v>2</v></c></row><row r="3"><c r="B3"><v>3</v></c></row></sheetData></worksheet>"#;
        let result = update_worksheet_dimension(xml);
        assert!(result.contains("A1:C3"));
    }

    #[test]
    fn update_worksheet_dimension_noop_for_empty() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1"/><sheetData/></worksheet>"#;
        let result = update_worksheet_dimension(xml);
        assert!(result.contains("A1"));
    }

    // ── parse_cell_reference 覆盖 ─────────────────────────────────────

    #[test]
    fn parse_cell_reference_simple() {
        assert_eq!(parse_cell_reference("A1"), Some((1, 1)));
        assert_eq!(parse_cell_reference("B2"), Some((2, 2)));
    }

    #[test]
    fn parse_cell_reference_with_dollar() {
        assert_eq!(parse_cell_reference("$A$1"), Some((1, 1)));
        assert_eq!(parse_cell_reference("$B$10"), Some((2, 10)));
    }

    #[test]
    fn parse_cell_reference_returns_none_for_invalid() {
        assert_eq!(parse_cell_reference(""), None);
        assert_eq!(parse_cell_reference("123"), None);
        assert_eq!(parse_cell_reference("A0"), None);
    }

    // ── attribute_value 覆盖 ──────────────────────────────────────────

    #[test]
    fn attribute_value_finds_value() {
        let xml = r#"<element name="test" value="123">"#;
        assert_eq!(attribute_value(xml, "name"), Some("test"));
        assert_eq!(attribute_value(xml, "value"), Some("123"));
    }

    #[test]
    fn attribute_value_returns_none_for_missing() {
        let xml = r#"<element name="test">"#;
        assert_eq!(attribute_value(xml, "missing"), None);
    }

    // ── all_cells 覆盖 ────────────────────────────────────────────────

    #[test]
    fn all_cells_finds_multiple_cells() {
        let xml = r#"<row><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>"#;
        let cells = all_cells(xml);
        assert_eq!(cells.len(), 2);
    }

    #[test]
    fn all_cells_handles_self_closing() {
        let xml = r#"<row><c r="A1"/></row>"#;
        let cells = all_cells(xml);
        assert_eq!(cells.len(), 1);
    }

    #[test]
    fn all_cells_empty_for_no_cells() {
        let cells = all_cells("<row/>");
        assert!(cells.is_empty());
    }

    // ── element_value 覆盖 ────────────────────────────────────────────

    #[test]
    fn element_value_finds_text() {
        let xml = "<author>Alice</author>";
        assert_eq!(element_value(xml, "author"), Some("Alice"));
    }

    #[test]
    fn element_value_returns_none_for_missing() {
        assert_eq!(element_value("<other/>", "author"), None);
    }

    // ── replace_attribute 覆盖 ────────────────────────────────────────

    #[test]
    fn replace_attribute_updates() {
        let xml = r#"<element name="old">"#;
        let result = replace_attribute(xml, "name", "new");
        assert_eq!(result, r#"<element name="new">"#);
    }

    #[test]
    fn replace_attribute_noop_for_missing() {
        let xml = "<element>";
        let result = replace_attribute(xml, "missing", "value");
        assert_eq!(result, xml);
    }

    // ── replace_tag_attribute 覆盖 ────────────────────────────────────

    #[test]
    fn replace_tag_attribute_updates() {
        let xml = r#"<dimension ref="A1:A1"/>"#;
        let result = replace_tag_attribute(xml, "dimension", "ref", "A1:B2");
        assert!(result.contains("A1:B2"));
    }

    #[test]
    fn replace_tag_attribute_noop_for_missing_tag() {
        let xml = "<worksheet/>";
        let result = replace_tag_attribute(xml, "dimension", "ref", "A1:B2");
        assert_eq!(result, xml);
    }

    // ── remove_attribute 覆盖 ─────────────────────────────────────────

    #[test]
    fn remove_attribute_removes() {
        let xml = r#"<element name="test" id="1">"#;
        let result = remove_attribute(xml, "name");
        assert!(!result.contains("name="));
        assert!(result.contains("id=\"1\""));
    }

    #[test]
    fn remove_attribute_noop_for_missing() {
        let xml = r#"<element id="1">"#;
        let result = remove_attribute(xml, "name");
        assert_eq!(result, xml);
    }

    // ── append_sparse_rows 覆盖 ───────────────────────────────────────

    #[test]
    fn append_sparse_rows_adds_to_empty_sheet() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1"/><sheetData/></worksheet>"#;
        let rows = vec![vec![(0, TemplateCellValue::Number("1".into()))]];
        let (result, next) = append_sparse_rows(xml, &rows, &[], &[], &[]).unwrap();
        assert_eq!(next, 2);
        assert!(result.contains("<row r=\"1\">"));
    }

    #[test]
    fn append_sparse_rows_adds_to_existing() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
        let rows = vec![vec![(0, TemplateCellValue::Number("2".into()))]];
        let (result, next) = append_sparse_rows(xml, &rows, &[], &[], &[]).unwrap();
        assert_eq!(next, 3);
        assert!(result.contains("<row r=\"2\">"));
    }

    #[test]
    fn append_sparse_rows_with_height() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1"/><sheetData/></worksheet>"#;
        let rows = vec![vec![(0, TemplateCellValue::Number("1".into()))]];
        let heights = vec![Some(30)];
        let (result, _) = append_sparse_rows(xml, &rows, &heights, &[], &[]).unwrap();
        assert!(result.contains("ht=\"30\""));
        assert!(result.contains("customHeight=\"1\""));
    }

    #[test]
    fn append_sparse_rows_with_absent() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1"/><sheetData/></worksheet>"#;
        let rows = vec![
            vec![(0, TemplateCellValue::Number("1".into()))],
            vec![(0, TemplateCellValue::Number("2".into()))],
        ];
        let absent = vec![false, true];
        let (result, next) = append_sparse_rows(xml, &rows, &[], &[], &absent).unwrap();
        assert_eq!(next, 3);
        // 只有一行被追加
        assert!(result.contains("<row r=\"1\">"));
    }

    #[test]
    fn append_sparse_rows_with_styles() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1"/><sheetData/></worksheet>"#;
        let rows = vec![vec![(0, TemplateCellValue::Number("1".into()))]];
        let styles = vec![vec![Some(3)]];
        let (result, _) = append_sparse_rows(xml, &rows, &[], &styles, &[]).unwrap();
        assert!(result.contains("s=\"3\""));
    }

    // ── apply_column_widths 覆盖 ──────────────────────────────────────

    #[test]
    fn apply_column_widths_inserts_before_sheet_data() {
        let xml = "<worksheet><sheetData/></worksheet>";
        let result = apply_column_widths(xml, &[(0, 20)]).unwrap();
        assert!(result.contains("<cols>"));
        assert!(result.contains("width=\"20\""));
    }

    #[test]
    fn apply_column_widths_appends_to_existing_cols() {
        let xml = r#"<worksheet><cols><col min="1" max="1" width="10" customWidth="1"/></cols><sheetData/></worksheet>"#;
        let result = apply_column_widths(xml, &[(1, 30)]).unwrap();
        assert!(result.contains("width=\"30\""));
    }

    #[test]
    fn apply_column_widths_replaces_self_closing_cols() {
        let xml = "<worksheet><cols/><sheetData/></worksheet>";
        let result = apply_column_widths(xml, &[(0, 15)]).unwrap();
        assert!(result.contains("<cols>"));
        assert!(result.contains("width=\"15\""));
    }

    // ── apply_merge_ranges 覆盖 ───────────────────────────────────────

    #[test]
    fn apply_merge_ranges_inserts_new() {
        // 使用一个不会与 dimension ref 重复的合并范围
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
        let ranges = vec![TemplateMergeRange { first_row: 0, first_column: 0, last_row: 2, last_column: 2 }];
        let result = apply_merge_ranges(xml, &ranges).unwrap();
        assert!(result.contains("<mergeCells"));
        assert!(result.contains("A1:C3"));
    }

    #[test]
    fn apply_merge_ranges_appends_to_existing() {
        let xml = r#"<?xml version="1.0"?><worksheet><dimension ref="A1:C3"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells></worksheet>"#;
        let ranges = vec![TemplateMergeRange { first_row: 2, first_column: 0, last_row: 2, last_column: 2 }];
        let result = apply_merge_ranges(xml, &ranges).unwrap();
        assert!(result.contains("A3:C3"));
        assert!(result.contains("count=\"2\""));
    }

    #[test]
    fn apply_merge_ranges_noop_if_already_present() {
        let xml = r#"<?xml version="1.0"?><worksheet><sheetData/><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells></worksheet>"#;
        let ranges = vec![TemplateMergeRange { first_row: 0, first_column: 0, last_row: 1, last_column: 1 }];
        let result = apply_merge_ranges(xml, &ranges).unwrap();
        assert_eq!(result, xml);
    }

    // ── TemplateCellValue::as_text 覆盖 ───────────────────────────────

    #[test]
    fn as_text_all_variants() {
        assert_eq!(TemplateCellValue::Empty.as_text(), "");
        assert_eq!(TemplateCellValue::Text("hi".into()).as_text(), "hi");
        assert_eq!(TemplateCellValue::Bool(true).as_text(), "true");
        assert_eq!(TemplateCellValue::Number("42".into()).as_text(), "42");
        assert_eq!(TemplateCellValue::Date("2024-01".into()).as_text(), "2024-01");
        assert_eq!(TemplateCellValue::Formula("SUM".into()).as_text(), "SUM");
        assert_eq!(TemplateCellValue::Error("#ERR".into()).as_text(), "#ERR");
    }

    #[test]
    fn shift_formula_rows_handles_local_qualified_and_string_literals() {
        assert_eq!(shift_formula_rows("SUM(A1:A3)", "S", 2, 1, true), "SUM(A1:A4)");
        assert_eq!(shift_formula_rows("A1+B2", "S", 2, 1, true), "A1+B3");
        assert_eq!(
            shift_formula_rows("'QC-1明细表'!E12", "QC-1明细表", 10, 1, false),
            "'QC-1明细表'!E13"
        );
        assert_eq!(
            shift_formula_rows("'QC-1明细表'!E12", "Other", 10, 1, false),
            "'QC-1明细表'!E12"
        );
        assert_eq!(shift_formula_rows("\"A2\"&A2", "S", 2, 1, true), "\"A2\"&A3");
        assert_eq!(shift_formula_rows("$A$3+$B2", "S", 2, 1, true), "$A$4+$B3");
    }

    #[test]
    fn insert_rows_shifts_rows_formulas_merges_and_copies_anchor_style() {
        let xml = r#"<worksheet><dimension ref="A1:B3"/><sheetData><row r="1" ht="20" customHeight="1"><c r="A1" s="1"><v>1</v></c><c r="B1" s="5"><v>2</v></c></row><row r="2"><c r="A2" s="2"><f>SUM(A1:A2)</f></c></row><row r="3"><c r="A3"><f>A3+1</f></c></row></sheetData><mergeCells count="1"><mergeCell ref="A2:B3"/></mergeCells></worksheet>"#;
        let out = insert_rows_in_sheet_xml(xml, 1, 1, "Sheet1").unwrap();
        assert!(out.contains(
            "<row r=\"2\" ht=\"20\" customHeight=\"1\"><c r=\"A2\" s=\"1\"/><c r=\"B2\" s=\"5\"/></row>"
        ));
        assert!(out.contains("<row r=\"3\"><c r=\"A3\" s=\"2\"><f>SUM(A1:A3)</f></c></row>"));
        assert!(out.contains("<c r=\"A4\"><f>A4+1</f></c>"));
        assert!(out.contains("<mergeCell ref=\"A3:B4\"/>"));
    }

    #[test]
    fn insert_rows_expands_merge_spanning_insertion_point() {
        let xml = r#"<worksheet><dimension ref="A1:B3"/><sheetData><row r="1"><c r="A1"/></row><row r="2"><c r="A2"/></row><row r="3"><c r="A3"/></row></sheetData><mergeCells count="1"><mergeCell ref="A1:B3"/></mergeCells></worksheet>"#;
        let out = insert_rows_in_sheet_xml(xml, 1, 1, "Sheet1").unwrap();
        assert!(out.contains("<mergeCell ref=\"A1:B4\"/>"));
    }
}
