//! OOXML 文字编辑：按段落字节区间重写 `word/document.xml`，输出可打开的副本。
//!
//! 设计目标是最小侵入：只替换段落的文字内容，保留段落属性（`w:pPr`）与首个字符属性
//! （`w:rPr`），因此字号、缩进、对齐、项目符号等格式在编辑后保持原样；图片、表格、
//! 页眉页脚等其它内容与部件原封不动地复制到新包。

use crate::limits;
use crate::model::{Document, SourceSpan};
use crate::xml;
use crate::{Error, Result};
use serde::{Deserialize, Serialize};
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

/// 一次段落文字替换：`part` 是 ZIP 内的部件路径，`start`/`end` 是该部件内部的字节区间。
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextEdit {
    pub part: String,
    pub start: u32,
    pub end: u32,
    pub text: String,
}

/// 从模型里的 `source` / `sourceParts` 还原成可直接提交的编辑项
pub fn text_edit(
    document: &Document,
    span: SourceSpan,
    text: impl Into<String>,
) -> Option<TextEdit> {
    let part = document.source_parts.get(span.part as usize)?.clone();
    Some(TextEdit {
        part,
        start: span.start,
        end: span.end,
        text: text.into(),
    })
}

/// 解析平台层传来的编辑 JSON（数组）
pub fn edits_from_json(json: &str) -> Result<Vec<TextEdit>> {
    let edits: Vec<TextEdit> = serde_json::from_str(json)?;
    if edits.len() > limits::current().max_text_edits {
        return Err(Error::Limit("Too many text edits in one batch"));
    }
    Ok(edits)
}

/// 把同一部件的多个编辑应用到 XML 字节上；区间必须互不重叠，函数内部按起点倒序替换。
pub fn apply_edits_to_part(xml_bytes: &[u8], edits: &[TextEdit]) -> Result<Vec<u8>> {
    let mut ordered: Vec<&TextEdit> = edits.iter().collect();
    ordered.sort_by_key(|edit| std::cmp::Reverse(edit.start));
    let mut output = xml_bytes.to_vec();
    let mut previous_start = u32::MAX;
    for edit in ordered {
        if edit.end < edit.start || edit.end as usize > output.len() {
            return Err(Error::Invalid("Text edit range is outside the part"));
        }
        // 倒序替换，因此后一个（更靠前）区间的 end 必须不超过上一个区间的 start
        if edit.end > previous_start {
            return Err(Error::Invalid("Overlapping text edit ranges"));
        }
        previous_start = edit.start;
        let rewritten =
            rewrite_paragraph(&output, edit.start as usize, edit.end as usize, &edit.text)?;
        output = rewritten;
    }
    Ok(output)
}

/// 重写单个段落：保留段落属性与首个 run 的字符属性，只替换文字
pub fn rewrite_paragraph(
    xml_bytes: &[u8],
    start: usize,
    end: usize,
    text: &str,
) -> Result<Vec<u8>> {
    if start >= end || end > xml_bytes.len() {
        return Err(Error::Invalid("Paragraph range is outside the part"));
    }
    let slice = &xml_bytes[start..end];
    if !slice.starts_with(b"<w:p") {
        return Err(Error::Invalid(
            "Edit range does not start at a DOCX paragraph",
        ));
    }
    let open_end = slice
        .iter()
        .position(|byte| *byte == b'>')
        .ok_or(Error::Invalid("Truncated DOCX paragraph"))?;
    let open_tag = &slice[..=open_end];
    let paragraph_properties = inner_element(slice, b"<w:pPr", b"</w:pPr>");
    let run_properties = inner_element(slice, b"<w:rPr", b"</w:rPr>");
    let run = format!(
        "<w:r>{}{}</w:r>",
        run_properties.as_deref().unwrap_or(""),
        text_runs(text)
    );
    let mut replacement = Vec::with_capacity(slice.len().max(run.len()) + 32);
    replacement.extend_from_slice(open_tag);
    replacement.extend_from_slice(
        paragraph_properties
            .as_deref()
            .unwrap_or_default()
            .as_bytes(),
    );
    replacement.extend_from_slice(run.as_bytes());
    replacement.extend_from_slice(b"</w:p>");
    let mut output = Vec::with_capacity(xml_bytes.len() - slice.len() + replacement.len());
    output.extend_from_slice(&xml_bytes[..start]);
    output.extend_from_slice(&replacement);
    output.extend_from_slice(&xml_bytes[end..]);
    Ok(output)
}

/// 取出 `<tag ...>...</tag>` 的完整片段（含开闭标签）；自闭合标签返回 None
fn inner_element(source: &[u8], open: &[u8], close: &[u8]) -> Option<String> {
    let start = find(source, open)?;
    let after_open = start + open.len();
    let tag_end = source[after_open..].iter().position(|byte| *byte == b'>')? + after_open;
    if source[tag_end - 1] == b'/' {
        return None;
    }
    let close_start = find(&source[tag_end..], close)? + tag_end;
    let end = close_start + close.len();
    String::from_utf8(source[start..end].to_vec()).ok()
}

fn find(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    if needle.is_empty() || haystack.len() < needle.len() {
        return None;
    }
    haystack
        .windows(needle.len())
        .position(|window| window == needle)
}

/// 文本转 `w:r` 内的 `w:t` 序列，换行按软回车 `<w:br/>` 处理
fn text_runs(text: &str) -> String {
    let mut out = String::new();
    for (index, line) in text.split('\n').enumerate() {
        if index > 0 {
            out.push_str("<w:br/>");
        }
        let line = line.strip_suffix('\r').unwrap_or(line);
        out.push_str("<w:t xml:space=\"preserve\">");
        out.push_str(&escape_xml(line));
        out.push_str("</w:t>");
    }
    out
}

fn escape_xml(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            _ => out.push(character),
        }
    }
    out
}

/// 生成编辑后的 ZIP 字节：只替换被编辑的部件，其余部件原样复制
pub fn edited_archive(source: &Path, edits: &[TextEdit]) -> Result<Vec<u8>> {
    if edits.is_empty() {
        return Err(Error::Invalid("No text edits to apply"));
    }
    let file = std::fs::File::open(source)?;
    let mut archive = ZipArchive::new(file)?;
    // 先按部件聚合，同一部件只重写一次
    let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
    for edit in edits {
        if parts.iter().any(|(part, _)| *part == edit.part) {
            continue;
        }
        let mut bytes = Vec::new();
        {
            let mut entry = archive
                .by_name(&edit.part)
                .map_err(|_| Error::Invalid("Edited part is missing from the package"))?;
            entry.read_to_end(&mut bytes)?;
        }
        let batch: Vec<TextEdit> = edits
            .iter()
            .filter(|candidate| candidate.part == edit.part)
            .cloned()
            .collect();
        parts.push((edit.part.clone(), apply_edits_to_part(&bytes, &batch)?));
    }

    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)?;
        let name = entry.name().to_owned();
        let method = entry.compression();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes)?;
        drop(entry);
        if let Some((_, replacement)) = parts.iter().find(|(part, _)| *part == name) {
            bytes = replacement.clone();
        }
        let options = SimpleFileOptions::default()
            .compression_method(if method == CompressionMethod::Stored {
                CompressionMethod::Stored
            } else {
                CompressionMethod::Deflated
            })
            .large_file(bytes.len() as u64 > u32::MAX as u64);
        writer
            .start_file(name, options)
            .map_err(|error| Error::Invalid(Box::leak(error.to_string().into_boxed_str())))?;
        writer.write_all(&bytes)?;
    }
    let cursor = writer
        .finish()
        .map_err(|error| Error::Invalid(Box::leak(error.to_string().into_boxed_str())))?;
    Ok(cursor.into_inner())
}

/// 把编辑后的副本保存到目标路径（源文件保持不变）
pub fn save_edited_copy(source: &Path, destination: &Path, edits: &[TextEdit]) -> Result<()> {
    ensure_editable(source)?;
    let bytes = edited_archive(source, edits)?;
    let parts: Vec<&str> = edits.iter().map(|edit| edit.part.as_str()).collect();
    validate(&bytes, &parts)?;
    let mut file = std::fs::File::create(destination)?;
    file.write_all(&bytes)?;
    file.sync_all()?;
    Ok(())
}

/// 编辑后重新解析并序列化，供宿主刷新预览
pub fn edited_json(source: &Path, edits_json: &str, scope: crate::Scope) -> Result<String> {
    let edits = edits_from_json(edits_json)?;
    let bytes = edited_archive(source, &edits)?;
    let document = crate::parse_reader_scoped(Cursor::new(bytes), scope)?;
    Ok(serde_json::to_string(&document)?)
}

/// 基本结构校验：确保重写后的包仍是可解析的 OOXML，避免写入坏文件
fn validate(bytes: &[u8], parts: &[&str]) -> Result<()> {
    let mut package = crate::Package::new(Cursor::new(bytes.to_vec()))?;
    for part in parts {
        let root: xml::Node = package.xml(part)?;
        if root.name.is_empty() {
            return Err(Error::Invalid("Edited package has an empty part"));
        }
    }
    Ok(())
}

/// 旧版二进制格式不支持回写（行内字符串表、分片表结构无法安全增量修改）
pub fn ensure_editable(path: &Path) -> Result<()> {
    let mut file = std::fs::File::open(path)?;
    if crate::legacy::has_legacy_signature(&mut file)? {
        return Err(Error::Invalid(
            "Legacy DOC/XLS/PPT files are read-only; convert to DOCX/XLSX/PPTX to edit",
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used, clippy::expect_used)]

    use super::*;

    const PARAGRAPH: &str = r#"<w:p w:rsidR="00A1"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>旧文本</w:t></w:r><w:r><w:t>尾段</w:t></w:r></w:p>"#;

    fn document(xml: &str) -> Vec<u8> {
        format!(r#"<?xml version="1.0"?><w:document xmlns:w="w">{xml}</w:document>"#).into_bytes()
    }

    #[test]
    fn rewrite_keeps_paragraph_and_run_properties() {
        let xml = document(PARAGRAPH);
        let start = find(&xml, PARAGRAPH.as_bytes()).unwrap();
        let end = start + PARAGRAPH.len();
        let output = rewrite_paragraph(&xml, start, end, "新文本\n第二行").unwrap();
        let text = String::from_utf8(output).unwrap();
        assert!(text.contains(r#"<w:jc w:val="center"/>"#));
        assert!(text.contains("<w:b/>"));
        assert!(text.contains("新文本"));
        assert!(text.contains("<w:br/>"));
        assert!(!text.contains("旧文本"));
        assert!(!text.contains("尾段"));
    }

    #[test]
    fn rewrite_escapes_markup_and_preserves_spaces() {
        let xml = document(PARAGRAPH);
        let start = find(&xml, PARAGRAPH.as_bytes()).unwrap();
        let output = rewrite_paragraph(&xml, start, start + PARAGRAPH.len(), " a<b&c ").unwrap();
        let text = String::from_utf8(output).unwrap();
        assert!(text.contains(r#"<w:t xml:space="preserve"> a&lt;b&amp;c </w:t>"#));
    }

    #[test]
    fn overlapping_or_out_of_range_edits_are_rejected() {
        let xml = document(PARAGRAPH);
        let start = find(&xml, PARAGRAPH.as_bytes()).unwrap() as u32;
        let part = "word/document.xml".to_owned();
        let first = TextEdit {
            part: part.clone(),
            start,
            end: start + 40,
            text: "A".into(),
        };
        let second = TextEdit {
            part,
            start: start + 20,
            end: start + 60,
            text: "B".into(),
        };
        assert!(apply_edits_to_part(&xml, &[first, second]).is_err());
        let outside = TextEdit {
            part: "word/document.xml".into(),
            start: 0,
            end: xml.len() as u32 + 10,
            text: "C".into(),
        };
        assert!(apply_edits_to_part(&xml, &[outside]).is_err());
    }

    #[test]
    fn edits_json_round_trip() {
        let json = r#"[{"part":"word/document.xml","start":10,"end":20,"text":"hi"}]"#;
        let edits = edits_from_json(json).unwrap();
        assert_eq!(edits.len(), 1);
        assert_eq!(edits[0].part, "word/document.xml");
    }
}
