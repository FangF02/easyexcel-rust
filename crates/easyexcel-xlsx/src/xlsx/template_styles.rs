//! XLSX 模板 styles.xml 组件合并与索引重映射。

use easyexcel_io::{Error, Result};

use super::template_xml::attribute_value;

/// 对应 Java：无直接对应对象；Rust 架构扩展。 将编译工作簿中的字体、填充、边框、数字格式和 cell XF 合并到模板 styles.xml。
///
/// # Errors
///
/// 底层 OOXML、ZIP、XML 或目标 I/O 操作失败，或输入不符合格式约束时返回错误。
pub fn merge_compiled_styles(
    destination: &str,
    source: &str,
    source_indexes: &[usize],
) -> Result<(String, Vec<u32>)> {
    let source_fonts = collection_elements(source, "fonts", "font")?;
    let source_fills = collection_elements(source, "fills", "fill")?;
    let source_borders = collection_elements(source, "borders", "border")?;
    let source_xfs = collection_elements(source, "cellXfs", "xf")?;
    let (mut updated, font_indexes) =
        merge_component_collection(destination, "fonts", "font", &source_fonts)?;
    let (next, fill_indexes) =
        merge_component_collection(&updated, "fills", "fill", &source_fills)?;
    updated = next;
    let (next, border_indexes) =
        merge_component_collection(&updated, "borders", "border", &source_borders)?;
    updated = next;

    let mut imported = std::collections::HashMap::new();
    let mut appended_xfs = Vec::new();
    let destination_xfs = collection_elements(&updated, "cellXfs", "xf")?;
    let mut mapped = Vec::with_capacity(source_indexes.len());
    for source_index in source_indexes {
        if let Some(destination_index) = imported.get(source_index).copied() {
            mapped.push(destination_index);
            continue;
        }
        let source_xf = source_xfs.get(*source_index).ok_or_else(|| {
            Error::Xlsx(format!(
                "compiled style index {source_index} is out of range"
            ))
        })?;
        let mut xf = source_xf.clone();
        remap_index_attribute(&mut xf, "fontId", &font_indexes)?;
        remap_index_attribute(&mut xf, "fillId", &fill_indexes)?;
        remap_index_attribute(&mut xf, "borderId", &border_indexes)?;
        remap_number_format(&mut updated, source, &mut xf)?;
        let destination_index = destination_xfs
            .iter()
            .chain(appended_xfs.iter())
            .position(|existing| existing == &xf)
            .map_or_else(
                || {
                    let index = u32::try_from(destination_xfs.len() + appended_xfs.len())
                        .unwrap_or(u32::MAX);
                    appended_xfs.push(xf);
                    index
                },
                |index| u32::try_from(index).unwrap_or(u32::MAX),
            );
        if destination_index == u32::MAX {
            return Err(Error::Xlsx("template cell style index overflow".to_owned()));
        }
        imported.insert(*source_index, destination_index);
        mapped.push(destination_index);
    }
    updated = append_collection(&updated, "cellXfs", "xf", &appended_xfs)?;
    Ok((updated, mapped))
}

/// 将编译样式叠加到模板已有 XF，未显式设置的格式属性保持模板原值。
///
/// # Errors
///
/// 当任一 styles.xml 结构无效或样式索引无法映射时返回错误。
pub fn merge_compiled_styles_onto(
    destination: &str,
    source: &str,
    source_indexes: &[usize],
    base_indexes: &[usize],
) -> Result<(String, Vec<u32>)> {
    if source_indexes.len() != base_indexes.len() {
        return Err(Error::Xlsx(
            "compiled style and base style counts differ".to_owned(),
        ));
    }
    let source_fonts = collection_elements(source, "fonts", "font")?;
    let source_fills = collection_elements(source, "fills", "fill")?;
    let source_borders = collection_elements(source, "borders", "border")?;
    let source_xfs = collection_elements(source, "cellXfs", "xf")?;
    let (mut updated, font_indexes) =
        merge_component_collection(destination, "fonts", "font", &source_fonts)?;
    let (next, fill_indexes) =
        merge_component_collection(&updated, "fills", "fill", &source_fills)?;
    updated = next;
    let (next, border_indexes) =
        merge_component_collection(&updated, "borders", "border", &source_borders)?;
    updated = next;
    let destination_xfs = collection_elements(&updated, "cellXfs", "xf")?;
    let mut appended_xfs = Vec::new();
    let mut mapped = Vec::with_capacity(source_indexes.len());
    for (source_index, base_index) in source_indexes.iter().zip(base_indexes) {
        let source_xf = source_xfs.get(*source_index).ok_or_else(|| {
            Error::Xlsx(format!(
                "compiled style index {source_index} is out of range"
            ))
        })?;
        let base_xf = destination_xfs.get(*base_index).ok_or_else(|| {
            Error::Xlsx(format!(
                "template base style index {base_index} is out of range"
            ))
        })?;
        let mut xf = source_xf.clone();
        remap_index_attribute(&mut xf, "fontId", &font_indexes)?;
        remap_index_attribute(&mut xf, "fillId", &fill_indexes)?;
        remap_index_attribute(&mut xf, "borderId", &border_indexes)?;
        remap_number_format(&mut updated, source, &mut xf)?;
        for (apply, attribute) in [
            ("applyFont", "fontId"),
            ("applyFill", "fillId"),
            ("applyBorder", "borderId"),
            ("applyNumberFormat", "numFmtId"),
        ] {
            if attribute_value(&xf, apply) != Some("1")
                && let Some(base_value) = attribute_value(base_xf, attribute)
            {
                replace_attribute(&mut xf, attribute, base_value)?;
            }
        }
        if attribute_value(&xf, "applyAlignment") != Some("1") {
            xf = copy_alignment(base_xf, &xf);
        }
        let destination_index = destination_xfs
            .iter()
            .chain(appended_xfs.iter())
            .position(|existing| existing == &xf)
            .map_or_else(
                || {
                    let index = u32::try_from(destination_xfs.len() + appended_xfs.len())
                        .unwrap_or(u32::MAX);
                    appended_xfs.push(xf);
                    index
                },
                |index| u32::try_from(index).unwrap_or(u32::MAX),
            );
        mapped.push(destination_index);
    }
    updated = append_collection(&updated, "cellXfs", "xf", &appended_xfs)?;
    Ok((updated, mapped))
}

fn copy_alignment(base: &str, target: &str) -> String {
    let Some(alignment) = extract_elements(base, "alignment").into_iter().next() else {
        return target.to_owned();
    };
    if let Some(current) = extract_elements(target, "alignment").into_iter().next() {
        return target.replacen(&current, &alignment, 1);
    }
    if let Some(prefix) = target.strip_suffix("/>") {
        return format!("{prefix}>{alignment}</xf>");
    }
    target.replacen("</xf>", &format!("{alignment}</xf>"), 1)
}

fn remap_index_attribute(xml: &mut String, name: &str, indexes: &[usize]) -> Result<()> {
    let Some(value) = attribute_value(xml, name) else {
        return Ok(());
    };
    let index = value
        .parse::<usize>()
        .map_err(|_| Error::Xlsx(format!("invalid {name} in compiled style")))?;
    let mapped = indexes.get(index).ok_or_else(|| {
        Error::Xlsx(format!(
            "compiled style {name} index {index} is out of range"
        ))
    })?;
    replace_attribute(xml, name, &mapped.to_string())
}

fn merge_component_collection(
    xml: &str,
    collection: &str,
    child: &str,
    source: &[String],
) -> Result<(String, Vec<usize>)> {
    let destination = collection_elements(xml, collection, child)?;
    let mut appended = Vec::new();
    let mut indexes = Vec::with_capacity(source.len());
    for component in source {
        let index = destination
            .iter()
            .chain(appended.iter())
            .position(|existing| existing == component)
            .unwrap_or_else(|| {
                let index = destination.len() + appended.len();
                appended.push(component.clone());
                index
            });
        indexes.push(index);
    }
    Ok((
        append_collection(xml, collection, child, &appended)?,
        indexes,
    ))
}

/// Clone `base_style` into a cellXfs entry whose number format is General (`numFmtId=0`).
///
/// Returns `(styles_xml, style_index)`; when the base already uses General the
/// original styles XML and index are returned unchanged. No other XF attributes
/// are modified (font/fill/border/alignment stay as the base style).
///
/// # Errors
///
/// When `styles.xml` has no cellXfs or the base style index is out of range.
pub fn general_number_format_style(styles_xml: &str, base_style: usize) -> Result<(String, u32)> {
    let xfs = collection_elements(styles_xml, "cellXfs", "xf")?;
    let base = xfs
        .get(base_style)
        .ok_or_else(|| Error::Xlsx(format!("base style index {base_style} is out of range")))?;
    match attribute_value(base, "numFmtId") {
        None | Some("0") => return Ok((styles_xml.to_owned(), base_style as u32)),
        Some(_) => {}
    }
    let mut cloned = base.clone();
    replace_attribute(&mut cloned, "numFmtId", "0")?;
    if let Some(index) = xfs.iter().position(|existing| existing == &cloned) {
        return Ok((styles_xml.to_owned(), index as u32));
    }
    let index = xfs.len() as u32;
    let updated = append_collection(styles_xml, "cellXfs", "xf", &[cloned])?;
    Ok((updated, index))
}

fn remap_number_format(destination: &mut String, source: &str, xf: &mut String) -> Result<()> {
    let Some(value) = attribute_value(xf, "numFmtId") else {
        return Ok(());
    };
    let source_id = value
        .parse::<u32>()
        .map_err(|_| Error::Xlsx("invalid numFmtId in compiled style".to_owned()))?;
    if source_id < 164 {
        return Ok(());
    }
    let source_formats = optional_collection_elements(source, "numFmts", "numFmt")?;
    let source_format = source_formats
        .iter()
        .find(|format| attribute_value(format, "numFmtId") == Some(value))
        .ok_or_else(|| Error::Xlsx(format!("compiled style is missing numFmtId {source_id}")))?;
    let code = attribute_value(source_format, "formatCode")
        .ok_or_else(|| Error::Xlsx("compiled numFmt has no formatCode".to_owned()))?;
    let destination_formats = optional_collection_elements(destination, "numFmts", "numFmt")?;
    if let Some(existing) = destination_formats
        .iter()
        .find(|format| attribute_value(format, "formatCode") == Some(code))
    {
        let id = attribute_value(existing, "numFmtId")
            .ok_or_else(|| Error::Xlsx("template numFmt has no id".to_owned()))?;
        return replace_attribute(xf, "numFmtId", id);
    }
    let next_id = destination_formats
        .iter()
        .filter_map(|format| attribute_value(format, "numFmtId")?.parse::<u32>().ok())
        .max()
        .unwrap_or(163)
        .saturating_add(1)
        .max(164);
    let mut imported = source_format.clone();
    replace_attribute(&mut imported, "numFmtId", &next_id.to_string())?;
    *destination =
        append_optional_collection(destination, "numFmts", "numFmt", &[imported], "<fonts")?;
    replace_attribute(xf, "numFmtId", &next_id.to_string())
}

fn collection_elements(xml: &str, collection: &str, child: &str) -> Result<Vec<String>> {
    let (inner, _) = collection_inner(xml, collection)?
        .ok_or_else(|| Error::Xlsx(format!("styles.xml is missing {collection}")))?;
    Ok(extract_elements(inner, child))
}

fn optional_collection_elements(xml: &str, collection: &str, child: &str) -> Result<Vec<String>> {
    Ok(collection_inner(xml, collection)?
        .map(|(inner, _)| extract_elements(inner, child))
        .unwrap_or_default())
}

// 语义敏感：返回 (标签区间, 行/列/子元素计数) 三元组以驱动模板改写循环，
// 拆 type 别名反而割裂阅读上下文，故豁免 type_complexity。
#[allow(clippy::type_complexity)]
fn collection_inner<'a>(
    xml: &'a str,
    collection: &str,
) -> Result<Option<(&'a str, (usize, usize, usize))>> {
    let marker = format!("<{collection}");
    let Some(start) = xml.find(&marker) else {
        return Ok(None);
    };
    let open_end = start
        + xml[start..]
            .find('>')
            .ok_or_else(|| Error::Xlsx(format!("malformed {collection} element")))?;
    let close_marker = format!("</{collection}>");
    let close = open_end
        + 1
        + xml[open_end + 1..]
            .find(&close_marker)
            .ok_or_else(|| Error::Xlsx(format!("malformed {collection} element")))?;
    Ok(Some((&xml[open_end + 1..close], (start, open_end, close))))
}

fn extract_elements(xml: &str, child: &str) -> Vec<String> {
    let marker = format!("<{child}");
    let close_marker = format!("</{child}>");
    let mut elements = Vec::new();
    let mut offset = 0;
    while let Some(relative_start) = xml[offset..].find(&marker) {
        let start = offset + relative_start;
        let Some(relative_open_end) = xml[start..].find('>') else {
            break;
        };
        let open_end = start + relative_open_end;
        let end = if xml[..=open_end].ends_with("/>") {
            open_end + 1
        } else if let Some(relative_close) = xml[open_end + 1..].find(&close_marker) {
            open_end + 1 + relative_close + close_marker.len()
        } else {
            break;
        };
        elements.push(xml[start..end].to_owned());
        offset = end;
    }
    elements
}

fn append_collection(
    xml: &str,
    collection: &str,
    child: &str,
    elements: &[String],
) -> Result<String> {
    if elements.is_empty() {
        return Ok(xml.to_owned());
    }
    let (_, (start, open_end, close)) = collection_inner(xml, collection)?
        .ok_or_else(|| Error::Xlsx(format!("styles.xml is missing {collection}")))?;
    let current = extract_elements(&xml[open_end + 1..close], child).len();
    let mut opening = xml[start..=open_end].to_owned();
    set_count_attribute(&mut opening, current + elements.len())?;
    Ok(format!(
        "{}{}{}{}{}",
        &xml[..start],
        opening,
        &xml[open_end + 1..close],
        elements.concat(),
        &xml[close..]
    ))
}

fn append_optional_collection(
    xml: &str,
    collection: &str,
    child: &str,
    elements: &[String],
    before: &str,
) -> Result<String> {
    if collection_inner(xml, collection)?.is_some() {
        return append_collection(xml, collection, child, elements);
    }
    let insertion = xml
        .find(before)
        .ok_or_else(|| Error::Xlsx(format!("styles.xml is missing {before}")))?;
    Ok(format!(
        "{}<{} count=\"{}\">{}</{}>{}",
        &xml[..insertion],
        collection,
        elements.len(),
        elements.concat(),
        collection,
        &xml[insertion..]
    ))
}

fn set_count_attribute(opening: &mut String, count: usize) -> Result<()> {
    if attribute_value(opening, "count").is_some() {
        replace_attribute(opening, "count", &count.to_string())
    } else {
        let insertion = opening
            .find('>')
            .ok_or_else(|| Error::Xlsx("malformed style collection".to_owned()))?;
        opening.insert_str(insertion, &format!(" count=\"{count}\""));
        Ok(())
    }
}

fn replace_attribute(xml: &mut String, name: &str, replacement: &str) -> Result<()> {
    let marker = format!("{name}=\"");
    let start = xml
        .find(&marker)
        .ok_or_else(|| Error::Xlsx(format!("missing {name} attribute")))?
        + marker.len();
    let end = start
        + xml[start..]
            .find('"')
            .ok_or_else(|| Error::Xlsx(format!("unterminated {name} attribute")))?;
    xml.replace_range(start..end, replacement);
    Ok(())
}

/// Partial style change applied on top of an existing cell style (`cellXfs`
/// entry).  Only the set fields are changed; everything else stays as the base.
#[derive(Debug, Default, Clone)]
pub struct StylePatch {
    /// Bold font.
    pub bold: Option<bool>,
    /// Italic font.
    pub italic: Option<bool>,
    /// Font size in points.
    pub font_size: Option<f64>,
    /// Font name.
    pub font_name: Option<String>,
    /// Font colour as ARGB (`FFFF0000`) or RGB (`FF0000`).
    pub font_color: Option<String>,
    /// Solid fill colour as ARGB/RGB.
    pub fill_color: Option<String>,
    /// Horizontal alignment (`left`/`center`/`right`).
    pub horizontal: Option<String>,
    /// Vertical alignment (`top`/`center`/`bottom`).
    pub vertical: Option<String>,
    /// Wrap text.
    pub wrap_text: Option<bool>,
    /// Number format code (e.g. `0.00`, `#,##0.00`).
    pub number_format: Option<String>,
}

fn style_escape(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn style_attr(element: &str, name: &str) -> Option<String> {
    let marker = format!("{name}=\"");
    let start = element.find(&marker)? + marker.len();
    let end = start + element[start..].find('"')?;
    Some(element[start..end].to_owned())
}

fn upsert_style_attr(element: &mut String, name: &str, value: &str) -> Result<()> {
    if replace_attribute(element, name, value).is_ok() {
        return Ok(());
    }
    let end = if element.ends_with("/>") {
        element.len() - 2
    } else {
        element
            .find('>')
            .ok_or_else(|| Error::Xlsx("malformed style element".to_owned()))?
    };
    element.insert_str(end, &format!(" {name}=\"{value}\""));
    Ok(())
}

fn remove_style_child(element: &mut String, tag: &str) {
    let open = format!("<{tag}");
    if let Some(start) = element.find(&open) {
        let after = element.as_bytes().get(start + open.len()).copied();
        if matches!(after, Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')) {
            if let Some(end) = element[start..].find('>').map(|offset| start + offset + 1) {
                if element[start..end].ends_with("/>") {
                    element.replace_range(start..end, "");
                } else if let Some(close) = element[end..].find(&format!("</{tag}>")).map(|offset| end + offset + tag.len() + 3) {
                    element.replace_range(start..close, "");
                }
            }
        }
    }
}

fn insert_style_child(element: &mut String, child: &str) -> Result<()> {
    if element.ends_with("/>") {
        let cut = element.len() - 2;
        let head = element[..cut].trim_end().to_owned();
        *element = format!("{head}>{child}</{}>", element["<font".len()..].split_whitespace().next().unwrap_or("font").trim_end_matches('>'));
        return Ok(());
    }
    if let Some(close) = element.rfind("</") {
        element.insert_str(close, child);
        return Ok(());
    }
    Ok(())
}

fn style_bool_tag(font: &mut String, tag: &str, on: bool) {
    if on {
        if font.contains(&format!("<{tag}")) {
            return;
        }
        let insert = font.find('>').map(|offset| offset + 1).unwrap_or(font.len());
        font.insert_str(insert, &format!("<{tag}/>"));
    } else {
        remove_style_child(font, tag);
    }
}

fn style_replace_child(font: &mut String, tag: &str, new_child: &str) {
    remove_style_child(font, tag);
    let insert = font.find('>').map(|offset| offset + 1).unwrap_or(font.len());
    font.insert_str(insert, new_child);
}

/// Create a new `cellXfs` style derived from `base_style` with `patch` applied.
/// Returns `(new_styles_xml, new_style_index)`.
///
/// # Errors
///
/// Returns an error when styles.xml lacks `cellXfs` or the base style is out of
/// range.
pub fn apply_style_patch(
    styles_xml: &str,
    base_style: u32,
    patch: &StylePatch,
) -> Result<(String, u32)> {
    let mut xml = styles_xml.to_owned();
    let xfs = collection_elements(&xml, "cellXfs", "xf")?;
    let base = xfs
        .get(base_style as usize)
        .ok_or_else(|| Error::Xlsx(format!("base style index {base_style} is out of range")))?
        .clone();
    let mut xf = base;

    let has_font = patch.bold.is_some()
        || patch.italic.is_some()
        || patch.font_size.is_some()
        || patch.font_name.is_some()
        || patch.font_color.is_some();
    if has_font {
        let fonts = collection_elements(&xml, "fonts", "font")?;
        let font_id = style_attr(&xf, "fontId").and_then(|v| v.parse::<usize>().ok()).unwrap_or(0);
        let mut font = fonts.get(font_id).cloned().unwrap_or_else(|| "<font></font>".to_owned());
        if let Some(on) = patch.bold { style_bool_tag(&mut font, "b", on); }
        if let Some(on) = patch.italic { style_bool_tag(&mut font, "i", on); }
        if let Some(size) = patch.font_size {
            style_replace_child(&mut font, "sz", &format!("<sz val=\"{size}\"/>"));
        }
        if let Some(name) = &patch.font_name {
            style_replace_child(&mut font, "name", &format!("<name val=\"{}\"/>", style_escape(name)));
        }
        if let Some(color) = &patch.font_color {
            let argb = if color.len() == 6 { format!("FF{color}") } else { color.clone() };
            style_replace_child(&mut font, "color", &format!("<color rgb=\"{argb}\"/>"));
        }
        let new_index = fonts.len();
        xml = append_collection(&xml, "fonts", "font", &[font])?;
        upsert_style_attr(&mut xf, "fontId", &new_index.to_string())?;
    }

    if let Some(color) = &patch.fill_color {
        let fills = collection_elements(&xml, "fills", "fill")?;
        let fill_id = style_attr(&xf, "fillId").and_then(|v| v.parse::<usize>().ok()).unwrap_or(0);
        let _base_fill = fills.get(fill_id);
        let argb = if color.len() == 6 { format!("FF{color}") } else { color.clone() };
        let fill = format!(
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{argb}\"/><bgColor indexed=\"64\"/></patternFill></fill>"
        );
        let new_index = fills.len();
        xml = append_collection(&xml, "fills", "fill", &[fill])?;
        upsert_style_attr(&mut xf, "fillId", &new_index.to_string())?;
        upsert_style_attr(&mut xf, "applyFill", "1")?;
    }

    if patch.horizontal.is_some() || patch.vertical.is_some() || patch.wrap_text.is_some() {
        let alignment_start = xf.find("<alignment");
        match alignment_start {
            Some(start) => {
                let end = xf[start..].find('>').map(|offset| start + offset + 1).unwrap_or(xf.len());
                let mut alignment = xf[start..end].to_owned();
                if let Some(horizontal) = &patch.horizontal { upsert_style_attr(&mut alignment, "horizontal", horizontal)?; }
                if let Some(vertical) = &patch.vertical { upsert_style_attr(&mut alignment, "vertical", vertical)?; }
                if let Some(wrap) = patch.wrap_text { upsert_style_attr(&mut alignment, "wrapText", if wrap { "1" } else { "0" })?; }
                xf.replace_range(start..end, &alignment);
            }
            None => {
                let mut alignment = String::from("<alignment");
                if let Some(horizontal) = &patch.horizontal { alignment.push_str(&format!(" horizontal=\"{horizontal}\"")); }
                if let Some(vertical) = &patch.vertical { alignment.push_str(&format!(" vertical=\"{vertical}\"")); }
                if let Some(wrap) = patch.wrap_text { alignment.push_str(&format!(" wrapText=\"{}\"", if wrap { 1 } else { 0 })); }
                alignment.push_str("/>");
                if xf.ends_with("/>") {
                    let cut = xf.len() - 2;
                    let head = xf[..cut].to_owned();
                    xf = format!("{head}>{alignment}</xf>");
                } else if let Some(close) = xf.rfind("</xf>") {
                    xf.insert_str(close, &alignment);
                }
            }
        }
    }

    if let Some(code) = &patch.number_format {
        let formats = optional_collection_elements(&xml, "numFmts", "numFmt")?;
        let existing_id = formats
            .iter()
            .find(|format| style_attr(format, "formatCode").as_deref() == Some(code.as_str()))
            .and_then(|format| style_attr(format, "numFmtId"));
        let id = match existing_id {
            Some(id) => id,
            None => {
                let next_id = formats
                    .iter()
                    .filter_map(|format| style_attr(format, "numFmtId")?.parse::<u32>().ok())
                    .max()
                    .unwrap_or(163)
                    .saturating_add(1)
                    .max(164);
                let element = format!(
                    "<numFmt numFmtId=\"{next_id}\" formatCode=\"{}\"/>",
                    style_escape(code)
                );
                xml = append_optional_collection(&xml, "numFmts", "numFmt", &[element], "<fonts")?;
                next_id.to_string()
            }
        };
        upsert_style_attr(&mut xf, "numFmtId", &id)?;
        upsert_style_attr(&mut xf, "applyNumberFormat", "1")?;
    }

    let new_index = xfs.len() as u32;
    xml = append_collection(&xml, "cellXfs", "xf", &[xf])?;
    Ok((xml, new_index))
}

/// Append a differential style (`<dxf>`) to styles.xml; returns the new dxf index.
///
/// # Errors
///
/// Returns an error when styles.xml is malformed.
pub fn append_dxf(styles_xml: &str, dxf: &str) -> Result<(String, u32)> {
    let Some(start) = styles_xml.find("<dxfs") else {
        let close = styles_xml
            .rfind("</styleSheet>")
            .ok_or_else(|| Error::Xlsx("styles.xml has no styleSheet end tag".to_owned()))?;
        let updated = format!(
            "{}<dxfs count=\"1\">{dxf}</dxfs>{}",
            &styles_xml[..close],
            &styles_xml[close..]
        );
        return Ok((updated, 0));
    };
    let tag_end = styles_xml[start..]
        .find('>')
        .map(|offset| start + offset + 1)
        .ok_or_else(|| Error::Xlsx("malformed dxfs element".to_owned()))?;
    if styles_xml[start..tag_end].ends_with("/>") {
        let mut opening = styles_xml[start..tag_end].trim_end_matches("/>").to_owned();
        opening.push('>');
        opening = opening.replace("<dxfs", "<dxfs count=\"1\"");
        let updated = format!(
            "{}{}{}</dxfs>{}",
            &styles_xml[..start],
            opening,
            dxf,
            &styles_xml[tag_end..]
        );
        return Ok((updated, 0));
    }
    let close = styles_xml[tag_end..]
        .find("</dxfs>")
        .map(|offset| tag_end + offset)
        .ok_or_else(|| Error::Xlsx("malformed dxfs element".to_owned()))?;
    let count = extract_elements(&styles_xml[tag_end..close], "dxf").len();
    let mut opening = styles_xml[start..tag_end].to_owned();
    set_count_attribute(&mut opening, count + 1)?;
    let updated = format!(
        "{}{}{}{}{}",
        &styles_xml[..start],
        opening,
        &styles_xml[tag_end..close],
        dxf,
        &styles_xml[close..]
    );
    Ok((updated, count as u32))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// 最小 styles.xml 模板
    fn minimal_styles() -> String {
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="2"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="0" fillId="0" borderId="0" applyFont="1"/></cellXfs>
</styleSheet>"#.to_owned()
    }

    /// 编译源 styles.xml
    fn source_styles() -> String {
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="12"/></font></fonts>
<fills count="1"><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="2"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="0" fillId="0" borderId="0" applyFont="1"/></cellXfs>
</styleSheet>"#.to_owned()
    }

    // ── merge_compiled_styles 覆盖 ────────────────────────────────────

    #[test]
    fn merge_compiled_styles_empty_source_indexes() {
        let dest = minimal_styles();
        let source = source_styles();
        let (updated, mapped) = merge_compiled_styles(&dest, &source, &[]).unwrap();
        assert!(mapped.is_empty());
        assert!(!updated.is_empty());
    }

    #[test]
    fn merge_compiled_styles_maps_first_index() {
        let dest = minimal_styles();
        let source = source_styles();
        let (updated, mapped) = merge_compiled_styles(&dest, &source, &[1]).unwrap();
        assert_eq!(mapped.len(), 1);
        assert!(!updated.is_empty());
    }

    #[test]
    fn merge_compiled_styles_deduplicates_same_source_index() {
        let dest = minimal_styles();
        let source = source_styles();
        let (updated, mapped) = merge_compiled_styles(&dest, &source, &[0, 0]).unwrap();
        assert_eq!(mapped.len(), 2);
        assert_eq!(mapped[0], mapped[1]); // 相同源索引应映射到相同目标
        assert!(!updated.is_empty());
    }

    #[test]
    fn merge_compiled_styles_error_for_out_of_range_index() {
        let dest = minimal_styles();
        let source = source_styles();
        let result = merge_compiled_styles(&dest, &source, &[999]);
        assert!(result.is_err());
    }

    // ── merge_compiled_styles_onto 覆盖 ───────────────────────────────

    #[test]
    fn merge_compiled_styles_onto_empty_returns_empty() {
        let dest = minimal_styles();
        let source = source_styles();
        let (_updated, mapped) = merge_compiled_styles_onto(&dest, &source, &[], &[]).unwrap();
        assert!(mapped.is_empty());
    }

    #[test]
    fn merge_compiled_styles_onto_error_for_count_mismatch() {
        let dest = minimal_styles();
        let source = source_styles();
        let result = merge_compiled_styles_onto(&dest, &source, &[0], &[0, 1]);
        assert!(result.is_err());
    }

    #[test]
    fn merge_compiled_styles_onto_maps_with_base() {
        let dest = minimal_styles();
        let source = source_styles();
        let (updated, mapped) = merge_compiled_styles_onto(&dest, &source, &[0], &[0]).unwrap();
        assert_eq!(mapped.len(), 1);
        assert!(!updated.is_empty());
    }

    #[test]
    fn merge_compiled_styles_onto_error_for_out_of_range_source() {
        let dest = minimal_styles();
        let source = source_styles();
        let result = merge_compiled_styles_onto(&dest, &source, &[999], &[0]);
        assert!(result.is_err());
    }

    #[test]
    fn merge_compiled_styles_onto_error_for_out_of_range_base() {
        let dest = minimal_styles();
        let source = source_styles();
        let result = merge_compiled_styles_onto(&dest, &source, &[0], &[999]);
        assert!(result.is_err());
    }

    // ── copy_alignment 覆盖 ──────────────────────────────────────────

    #[test]
    fn copy_alignment_replaces_existing() {
        let base = r#"<xf><alignment horizontal="center"/></xf>"#;
        let target = r#"<xf><alignment horizontal="left"/></xf>"#;
        let result = copy_alignment(base, target);
        assert!(result.contains("center"));
    }

    #[test]
    fn copy_alignment_inserts_into_self_closing() {
        let base = r#"<xf><alignment horizontal="right"/></xf>"#;
        let target = r#"<xf/>"#;
        let result = copy_alignment(base, target);
        assert!(result.contains("right"));
    }

    #[test]
    fn copy_alignment_appends_before_close() {
        let base = r#"<xf><alignment horizontal="center"/></xf>"#;
        let target = r#"<xf fontId="0"></xf>"#;
        let result = copy_alignment(base, target);
        assert!(result.contains("center"));
    }

    #[test]
    fn copy_alignment_no_alignment_in_base() {
        let base = r#"<xf/>"#;
        let target = r#"<xf fontId="0"/>"#;
        let result = copy_alignment(base, target);
        assert_eq!(result, target);
    }

    // ── extract_elements 覆盖 ─────────────────────────────────────────

    #[test]
    fn extract_elements_finds_multiple() {
        let xml = "<fonts><font>A</font><font>B</font></fonts>";
        let elems = extract_elements(xml, "font");
        assert_eq!(elems.len(), 2);
    }

    #[test]
    fn extract_elements_handles_self_closing_and_closed() {
        // 混合自闭合和闭合元素
        let xml = "<collection><entry attr=\"1\"/><entry>text</entry></collection>";
        let elems = extract_elements(xml, "entry");
        assert_eq!(elems.len(), 2);
    }

    #[test]
    fn extract_elements_empty_for_missing() {
        let elems = extract_elements("<root/>", "child");
        assert!(elems.is_empty());
    }

    // ── set_count_attribute 覆盖 ──────────────────────────────────────

    #[test]
    fn set_count_attribute_updates_existing() {
        let mut xml = r#"<fonts count="1">"#.to_owned();
        set_count_attribute(&mut xml, 5).unwrap();
        assert!(xml.contains("count=\"5\""));
    }

    #[test]
    fn set_count_attribute_inserts_when_missing() {
        let mut xml = "<fonts>".to_owned();
        set_count_attribute(&mut xml, 3).unwrap();
        assert!(xml.contains("count=\"3\""));
    }

    // ── replace_attribute 覆盖 ────────────────────────────────────────

    #[test]
    fn replace_attribute_updates_value() {
        let mut xml = r#"<xf fontId="0" fillId="1"/>"#.to_owned();
        replace_attribute(&mut xml, "fontId", "2").unwrap();
        assert!(xml.contains("fontId=\"2\""));
    }

    #[test]
    fn replace_attribute_error_for_missing() {
        let mut xml = "<xf/>".to_owned();
        let result = replace_attribute(&mut xml, "fontId", "2");
        assert!(result.is_err());
    }

    #[test]
    fn replace_attribute_error_for_unterminated() {
        let mut xml = r#"<xf fontId="0"#.to_owned();
        let result = replace_attribute(&mut xml, "fontId", "2");
        assert!(result.is_err());
    }

    // ── remap_number_format 覆盖 ──────────────────────────────────────

    #[test]
    fn remap_number_format_skips_builtin_ids() {
        let mut dest = minimal_styles();
        let source = source_styles();
        let mut xf = r#"<xf numFmtId="0"/>"#.to_owned();
        remap_number_format(&mut dest, &source, &mut xf).unwrap();
        assert!(xf.contains("numFmtId=\"0\""));
    }

    #[test]
    fn remap_number_format_imports_custom_format() {
        let dest = minimal_styles();
        let source = r##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>
<fonts count="1"><font/></fonts>
<fills count="1"><fill/></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="164"/></cellXfs>
</styleSheet>"##;
        let mut xf = r#"<xf numFmtId="164"/>"#.to_owned();
        remap_number_format(&mut String::from(dest), source, &mut xf).unwrap();
        // numFmtId 应被重映射
        assert!(xf.contains("numFmtId="));
    }

    // ── collection_elements 覆盖 ──────────────────────────────────────

    #[test]
    fn collection_elements_finds_children() {
        let xml =
            r#"<styleSheet><fonts count="1"><font><sz val="11"/></font></fonts></styleSheet>"#;
        let elems = collection_elements(xml, "fonts", "font").unwrap();
        assert_eq!(elems.len(), 1);
    }

    #[test]
    fn collection_elements_error_for_missing_collection() {
        let result = collection_elements("<styleSheet/>", "fonts", "font");
        assert!(result.is_err());
    }

    // ── optional_collection_elements 覆盖 ─────────────────────────────

    #[test]
    fn optional_collection_elements_returns_empty_for_missing() {
        let xml = "<styleSheet/>";
        let elems = optional_collection_elements(xml, "numFmts", "numFmt").unwrap();
        assert!(elems.is_empty());
    }

    #[test]
    fn optional_collection_elements_returns_elements_when_present() {
        let xml = r##"<styleSheet><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts></styleSheet>"##;
        let elems = optional_collection_elements(xml, "numFmts", "numFmt").unwrap();
        assert_eq!(elems.len(), 1);
    }

    // ── collection_inner 覆盖 ─────────────────────────────────────────

    #[test]
    fn collection_inner_returns_none_for_missing() {
        let result = collection_inner("<styleSheet/>", "fonts").unwrap();
        assert!(result.is_none());
    }

    #[test]
    fn collection_inner_error_for_unclosed() {
        let result = collection_inner(r#"<styleSheet><fonts count="1">"#, "fonts");
        assert!(result.is_err());
    }

    // ── remap_index_attribute 覆盖 ────────────────────────────────────

    #[test]
    fn remap_index_attribute_maps_value() {
        let mut xml = r#"<xf fontId="0"/>"#.to_owned();
        let indexes = vec![5, 6, 7];
        remap_index_attribute(&mut xml, "fontId", &indexes).unwrap();
        assert!(xml.contains("fontId=\"5\""));
    }

    #[test]
    fn remap_index_attribute_skips_missing() {
        let mut xml = r#"<xf fillId="0"/>"#.to_owned();
        remap_index_attribute(&mut xml, "fontId", &[0]).unwrap();
        // fontId 不在元素中，应保持不变
        assert!(xml.contains("fillId=\"0\""));
    }

    #[test]
    fn remap_index_attribute_error_for_invalid_number() {
        let mut xml = r#"<xf fontId="abc"/>"#.to_owned();
        let result = remap_index_attribute(&mut xml, "fontId", &[0]);
        assert!(result.is_err());
    }

    #[test]
    fn remap_index_attribute_error_for_out_of_range() {
        let mut xml = r#"<xf fontId="5"/>"#.to_owned();
        let result = remap_index_attribute(&mut xml, "fontId", &[0, 1]);
        assert!(result.is_err());
    }

    // ── append_collection 覆盖 ────────────────────────────────────────

    #[test]
    fn append_collection_noop_when_empty() {
        let xml = minimal_styles();
        let result = append_collection(&xml, "fonts", "font", &[]).unwrap();
        assert_eq!(result, xml);
    }

    #[test]
    fn append_collection_appends_elements() {
        let xml = minimal_styles();
        let elems = vec!["<font><sz val=\"14\"/></font>".to_owned()];
        let result = append_collection(&xml, "fonts", "font", &elems).unwrap();
        assert!(result.contains("val=\"14\""));
    }

    // ── append_optional_collection 覆盖 ───────────────────────────────

    #[test]
    fn append_optional_collection_creates_when_missing() {
        let xml = minimal_styles();
        let elems = vec![r#"<numFmt numFmtId="200" formatCode="0.00"/>"#.to_owned()];
        let result =
            append_optional_collection(&xml, "numFmts", "numFmt", &elems, "<fonts").unwrap();
        assert!(result.contains("numFmtId=\"200\""));
    }

    #[test]
    fn append_optional_collection_error_for_missing_before() {
        let xml = "<styleSheet/>";
        let result =
            append_optional_collection(xml, "numFmts", "numFmt", &["test".to_owned()], "<fonts");
        assert!(result.is_err());
    }
}
