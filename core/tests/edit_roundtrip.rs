//! 编辑回写端到端测试：解析 → 取段落区间 → 改文字 → 存副本 → 重新解析。

pub mod support;

use jz_office_core::{edit, parse_reader, Scope, TextEdit};
use std::io::Cursor;
use support::{
    docx,
    package::{archive, TestResult},
};

fn edited_document(xml: &str, text: &str) -> TestResult<String> {
    let mut parts = docx::parts();
    support::package::replace(&mut parts, "word/document.xml", xml);
    let bytes = archive(&parts)?;
    let document = parse_reader(Cursor::new(bytes.clone()))?;
    let paragraph = document
        .blocks
        .iter()
        .flat_map(|block| block.paragraphs.iter())
        .find(|paragraph| paragraph.source.is_some())
        .ok_or("no paragraph span")?;
    let span = paragraph.source.ok_or("no span")?;
    let part = document
        .source_parts
        .get(span.part as usize)
        .ok_or("missing part")?
        .clone();
    let edit = TextEdit {
        part,
        start: span.start,
        end: span.end,
        text: text.to_owned(),
    };
    let rewritten = edit::apply_edits_to_part(xml.as_bytes(), &[edit])?;
    Ok(String::from_utf8(rewritten)?)
}

const DOCUMENT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>原文</w:t></w:r></w:p></w:body></w:document>"#;

#[test]
fn paragraph_span_points_at_the_source_paragraph() -> TestResult {
    let mut parts = docx::parts();
    support::package::replace(&mut parts, "word/document.xml", DOCUMENT);
    let bytes = archive(&parts)?;
    let document = parse_reader(Cursor::new(bytes))?;
    assert_eq!(document.source_parts, vec!["word/document.xml".to_owned()]);
    let paragraph = &document.blocks[0].paragraphs[0];
    assert_eq!(paragraph.runs[0].text, "原文");
    let span = paragraph.source.ok_or("missing span")?;
    let slice = &DOCUMENT.as_bytes()[span.start as usize..span.end as usize];
    let slice = std::str::from_utf8(slice)?;
    assert!(slice.starts_with("<w:p>"));
    assert!(slice.ends_with("</w:p>"));
    Ok(())
}

#[test]
fn edited_paragraph_keeps_formatting_and_new_text() -> TestResult {
    let rewritten = edited_document(DOCUMENT, "改后的文字")?;
    assert!(rewritten.contains("改后的文字"));
    assert!(!rewritten.contains("原文"));
    assert!(rewritten.contains(r#"<w:jc w:val="center"/>"#));
    assert!(rewritten.contains("<w:b/>"));
    Ok(())
}

#[test]
fn saved_copy_round_trips_through_the_parser() -> TestResult {
    let mut parts = docx::parts();
    support::package::replace(&mut parts, "word/document.xml", DOCUMENT);
    let source = std::env::temp_dir().join("jz-edit-source.docx");
    let target = std::env::temp_dir().join("jz-edit-target.docx");
    std::fs::write(&source, archive(&parts)?)?;

    let document = jz_office_core::parse_path(&source)?;
    let span = document.blocks[0].paragraphs[0]
        .source
        .ok_or("missing span")?;
    let text_edit = edit::text_edit(&document, span, "保存后的正文").ok_or("missing part")?;
    edit::save_edited_copy(&source, &target, &[text_edit])?;

    let reopened = jz_office_core::parse_path(&target)?;
    assert_eq!(
        reopened.blocks[0].paragraphs[0].runs[0].text,
        "保存后的正文"
    );
    let json = jz_office_core::parse_path_scoped_to_json(&target, Scope::Full)?;
    assert!(json.contains("保存后的正文"));
    let _ = std::fs::remove_file(source);
    let _ = std::fs::remove_file(target);
    Ok(())
}

#[test]
fn legacy_binary_documents_refuse_editing() -> TestResult {
    let path = std::env::temp_dir().join("jz-edit-legacy.xls");
    // OLE2 魔数足以触发旧版分支
    let mut bytes = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    bytes.resize(1024, 0);
    std::fs::write(&path, bytes)?;
    let result = jz_office_core::ensure_editable(&path);
    assert!(result.is_err());
    let _ = std::fs::remove_file(path);
    Ok(())
}
