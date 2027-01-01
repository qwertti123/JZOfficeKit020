//! 大表 / 整表列宽定义的回归测试。
//!
//! 真实工作簿（Excel、WPS 给整表设列宽时）常写出
//! `<cols><col min="1" max="16384" width="12"/></cols>`：只有几列数据，却声明了 16384 列。
//! 旧实现把列样式放在固定 256 长度的数组里，这种文件会直接
//! `index out of bounds: the len is 256 but the index is 256` 崩溃。

use std::io::Cursor;

use jz_office_core::{parse_reader_scoped, Scope};

pub mod support;

use support::{
    package::{archive, replace, TestResult},
    xlsx,
};

/// 1800 行 × 5 列 + 整表列宽定义
fn wide_body(rows: usize) -> String {
    let mut body = String::from(r#"<cols><col min="1" max="16384" width="12" customWidth="1"/></cols><sheetData>"#);
    for row in 1..=rows {
        body.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}" t="inlineStr"><is><t>项目-{row}</t></is></c>"#
        ));
        for column in ['C', 'D', 'E'] {
            body.push_str(&format!(r#"<c r="{column}{row}"><v>{}.5</v></c>"#, row % 997));
        }
        body.push_str("</row>");
    }
    body.push_str("</sheetData>");
    body
}

#[test]
fn whole_table_column_width_definition_is_accepted() -> TestResult {
    let parts = xlsx::parts();
    let mut parts = parts;
    replace(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        &xlsx::sheet(&wide_body(1800)),
    );
    let bytes = archive(&parts)?;
    let document = parse_reader_scoped(Cursor::new(bytes), Scope::Full)?;

    let sheet = document
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Data")
        .expect("Data sheet is parsed");
    // 列宽数组按声明的列范围展开到 16384 列
    assert_eq!(sheet.column_widths.len(), 16_384);
    // 1800 行 × 5 列的单元格全部保留
    assert_eq!(sheet.cells.len(), 1800 * 5);
    assert_eq!(sheet.row_heights.len(), 1_800);
    Ok(())
}

#[test]
fn many_rows_stay_within_the_large_profile_budget() -> TestResult {
    let mut parts = xlsx::parts();
    replace(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        &xlsx::sheet(&wide_body(12_000)),
    );
    let bytes = archive(&parts)?;
    let document = parse_reader_scoped(Cursor::new(bytes), Scope::Full)?;
    let sheet = document
        .sheets
        .iter()
        .find(|sheet| sheet.name == "Data")
        .expect("Data sheet is parsed");
    assert_eq!(sheet.cells.len(), 12_000 * 5);
    assert_eq!(sheet.row_heights.len(), 12_000);
    Ok(())
}
