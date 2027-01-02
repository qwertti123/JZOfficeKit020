//! 旧版 `.doc` / `.xls` / `.ppt` 解析测试。
//!
//! 这些固件完全按格式规范手工构造（OLE2 复合文件 + BIFF8 记录 / Word FIB+分片表 /
//! PowerPoint 记录树），不依赖任何外部样例文件，因此可以在任意机器上复现。

use jz_office_core::model::Kind;
use jz_office_core::{parse_path, Scope};
use std::fs;
use std::path::PathBuf;

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

const SECTOR: usize = 512;

fn le16(value: u16) -> [u8; 2] {
    value.to_le_bytes()
}

fn le32(value: u32) -> [u8; 4] {
    value.to_le_bytes()
}

/// 构造 OLE2 复合文件。为简化固件，所有流都补齐到 4 KiB 以上，走常规 FAT 而不是迷你流。
fn compound(streams: &[(&str, Vec<u8>)]) -> Vec<u8> {
    let streams: Vec<(String, Vec<u8>)> = streams
        .iter()
        .map(|(name, data)| {
            let mut data = data.clone();
            data.resize(data.len().max(4096), 0);
            ((*name).to_owned(), data)
        })
        .collect();

    let dir_entries = 1 + streams.len();
    let dir_sectors = (dir_entries * 128).div_ceil(SECTOR);
    let stream_sectors: Vec<usize> = streams
        .iter()
        .map(|(_, data)| data.len().div_ceil(SECTOR))
        .collect();
    let data_sectors = dir_sectors + stream_sectors.iter().sum::<usize>();
    let mut fat_sectors = data_sectors.div_ceil(128);
    while (data_sectors + fat_sectors).div_ceil(128) > fat_sectors {
        fat_sectors = (data_sectors + fat_sectors).div_ceil(128);
    }
    let total_sectors = data_sectors + fat_sectors;

    let mut fat = vec![0xFFFF_FFFF_u32; fat_sectors * 128];
    let mut next_sector = fat_sectors;
    // 目录链
    for index in 0..dir_sectors {
        let sector = next_sector + index;
        fat[sector] = if index + 1 == dir_sectors {
            0xFFFF_FFFE
        } else {
            (sector + 1) as u32
        };
    }
    let dir_start = next_sector;
    next_sector += dir_sectors;
    let mut starts = Vec::new();
    for count in &stream_sectors {
        starts.push(next_sector);
        for index in 0..*count {
            let sector = next_sector + index;
            fat[sector] = if index + 1 == *count {
                0xFFFF_FFFE
            } else {
                (sector + 1) as u32
            };
        }
        next_sector += count;
    }
    for value in fat.iter_mut().take(fat_sectors) {
        *value = 0xFFFF_FFFD;
    }

    let mut out = vec![0_u8; SECTOR];
    out[0..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    out[0x18..0x1A].copy_from_slice(&le16(0x003E));
    out[0x1A..0x1C].copy_from_slice(&le16(0x0003));
    out[0x1C..0x1E].copy_from_slice(&le16(0xFFFE));
    out[0x1E..0x20].copy_from_slice(&le16(9));
    out[0x20..0x22].copy_from_slice(&le16(6));
    out[0x2C..0x30].copy_from_slice(&le32(fat_sectors as u32));
    out[0x30..0x34].copy_from_slice(&le32(dir_start as u32));
    out[0x38..0x3C].copy_from_slice(&le32(4096));
    out[0x3C..0x40].copy_from_slice(&le32(0xFFFF_FFFE));
    out[0x44..0x48].copy_from_slice(&le32(0xFFFF_FFFE));
    for index in 0..109 {
        let value = if index < fat_sectors {
            index as u32
        } else {
            0xFFFF_FFFF
        };
        out[0x4C + index * 4..0x50 + index * 4].copy_from_slice(&le32(value));
    }

    let mut body = vec![0_u8; total_sectors * SECTOR];
    for index in 0..fat_sectors {
        for slot in 0..128 {
            let value = fat[index * 128 + slot];
            let offset = index * SECTOR + slot * 4;
            body[offset..offset + 4].copy_from_slice(&le32(value));
        }
    }
    let dir_offset = dir_start * SECTOR;
    write_dir_entry(
        &mut body[dir_offset..dir_offset + 128],
        "Root Entry",
        5,
        None,
        0,
    );
    for (index, (name, data)) in streams.iter().enumerate() {
        let offset = dir_offset + (index + 1) * 128;
        write_dir_entry(
            &mut body[offset..offset + 128],
            name,
            2,
            Some(starts[index] as u32),
            data.len() as u64,
        );
    }
    let mut cursor = (dir_start + dir_sectors) * SECTOR;
    for (_, data) in &streams {
        body[cursor..cursor + data.len()].copy_from_slice(data);
        cursor += data.len().div_ceil(SECTOR) * SECTOR;
    }
    out.extend_from_slice(&body);
    out
}

fn write_dir_entry(entry: &mut [u8], name: &str, kind: u8, start: Option<u32>, size: u64) {
    let units: Vec<u16> = name.encode_utf16().collect();
    for (index, unit) in units.iter().enumerate() {
        entry[index * 2..index * 2 + 2].copy_from_slice(&le16(*unit));
    }
    entry[64..66].copy_from_slice(&le16(((units.len() + 1) * 2) as u16));
    entry[66] = kind;
    entry[67] = 1;
    for slot in 0..3 {
        entry[68 + slot * 4..72 + slot * 4].copy_from_slice(&le32(0xFFFF_FFFF));
    }
    if kind == 5 {
        entry[76..80].copy_from_slice(&le32(1));
    }
    entry[116..120].copy_from_slice(&le32(start.unwrap_or(0xFFFF_FFFE)));
    entry[120..128].copy_from_slice(&size.to_le_bytes());
}

// ---------------------------------------------------------------- BIFF8 固件

fn biff_record(kind: u16, data: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(4 + data.len());
    out.extend_from_slice(&le16(kind));
    out.extend_from_slice(&le16(data.len() as u16));
    out.extend_from_slice(data);
    out
}

fn biff_bof(data_type: u16) -> Vec<u8> {
    let mut data = vec![0_u8; 16];
    data[0..2].copy_from_slice(&le16(0x0600));
    data[2..4].copy_from_slice(&le16(data_type));
    biff_record(0x0809, &data)
}

fn sst_string(text: &str) -> Vec<u8> {
    let units: Vec<u16> = text.encode_utf16().collect();
    let mut out = Vec::new();
    out.extend_from_slice(&le16(units.len() as u16));
    out.push(0x01);
    for unit in units {
        out.extend_from_slice(&le16(unit));
    }
    out
}

fn xls_fixture() -> Vec<u8> {
    let mut sheet = Vec::new();
    sheet.extend(biff_bof(0x0010));
    // 行高 20 点 = 400（1/20 点）
    let mut row = vec![0_u8; 16];
    row[0..2].copy_from_slice(&le16(0));
    row[6..8].copy_from_slice(&le16(400));
    sheet.extend(biff_record(0x0208, &row));
    // 列宽 10 字符 = 2560（1/256 字符）
    let mut col = vec![0_u8; 12];
    col[0..2].copy_from_slice(&le16(0));
    col[2..4].copy_from_slice(&le16(0));
    col[4..6].copy_from_slice(&le16(2560));
    sheet.extend(biff_record(0x007D, &col));
    // A1 = SST[0]，B2 = SST[1]
    let mut labelsst = vec![0_u8; 10];
    labelsst[0..2].copy_from_slice(&le16(0));
    labelsst[2..4].copy_from_slice(&le16(0));
    labelsst[6..10].copy_from_slice(&le32(0));
    sheet.extend(biff_record(0x00FD, &labelsst));
    let mut labelsst = vec![0_u8; 10];
    labelsst[0..2].copy_from_slice(&le16(1));
    labelsst[2..4].copy_from_slice(&le16(1));
    labelsst[6..10].copy_from_slice(&le32(1));
    sheet.extend(biff_record(0x00FD, &labelsst));
    // A3 = 42.5
    let mut number = vec![0_u8; 14];
    number[0..2].copy_from_slice(&le16(2));
    number[2..4].copy_from_slice(&le16(0));
    number[6..14].copy_from_slice(&42.5_f64.to_le_bytes());
    sheet.extend(biff_record(0x0203, &number));
    // A4 = RK 整数 7
    let mut rk = vec![0_u8; 10];
    rk[0..2].copy_from_slice(&le16(3));
    rk[2..4].copy_from_slice(&le16(0));
    rk[6..10].copy_from_slice(&le32((7_i32 << 2 | 0x02) as u32));
    sheet.extend(biff_record(0x027E, &rk));
    // A1:B2 合并
    let mut merged = vec![0_u8; 10];
    merged[0..2].copy_from_slice(&le16(1));
    merged[2..4].copy_from_slice(&le16(0));
    merged[4..6].copy_from_slice(&le16(1));
    merged[6..8].copy_from_slice(&le16(0));
    merged[8..10].copy_from_slice(&le16(1));
    sheet.extend(biff_record(0x00E5, &merged));
    sheet.extend(biff_record(0x000A, &[]));

    let mut sst = Vec::new();
    sst.extend_from_slice(&le32(2));
    sst.extend_from_slice(&le32(2));
    sst.extend(sst_string("Alpha"));
    sst.extend(sst_string("中文"));

    let mut sheet_name = vec![0_u8; 8];
    sheet_name[4..6].copy_from_slice(&le16(0x0000));
    sheet_name[6] = 6;
    sheet_name[7] = 0x00;
    let mut name_bytes = b"Sheet1".to_vec();
    sheet_name.append(&mut name_bytes);

    let mut globals = Vec::new();
    globals.extend(biff_bof(0x0005));
    let boundsheet_offset = globals.len() + 4;
    globals.extend(biff_record(0x0085, &sheet_name));
    // BOUNDSHEET 的 lbPlyPos 指向 globals 结束后的表子流起点
    globals.extend(biff_record(0x00FC, &sst));
    globals.extend(biff_record(0x000A, &[]));
    let sheet_start = globals.len() as u32;
    globals[boundsheet_offset..boundsheet_offset + 4].copy_from_slice(&le32(sheet_start));

    let mut workbook = globals;
    workbook.extend(sheet);
    compound(&[("Workbook", workbook)])
}

// ---------------------------------------------------------------- Word 固件

fn doc_fixture() -> Vec<u8> {
    let text = "第一段\r第二段\r";
    let units: Vec<u16> = text.encode_utf16().collect();
    let mut word = vec![0_u8; 4096];
    word[0..2].copy_from_slice(&le16(0xA5EC));
    word[2..4].copy_from_slice(&le16(0x00C1));
    // fWhichTblStm = 1 → 1Table
    word[0x0A..0x0C].copy_from_slice(&le16(0x0200));
    let text_offset = 0x800_usize;
    word[0x18..0x1C].copy_from_slice(&le32(text_offset as u32));
    word[0x1C..0x20].copy_from_slice(&le32((text_offset + units.len() * 2) as u32));
    // FIB 结构：csw=14、cslw=22、cbRgFcLcb=93
    word[0x20..0x22].copy_from_slice(&le16(14));
    word[0x3E..0x40].copy_from_slice(&le16(22));
    word[0x98..0x9A].copy_from_slice(&le16(93));
    for (index, unit) in units.iter().enumerate() {
        let offset = text_offset + index * 2;
        word[offset..offset + 2].copy_from_slice(&le16(*unit));
    }

    // 1Table：Pcdt(0x02) + lcb + PlcPcd（两个 CP + 一个 PCD）
    let mut plc = Vec::new();
    plc.extend_from_slice(&le32(0));
    plc.extend_from_slice(&le32(units.len() as u32));
    plc.extend_from_slice(&le16(0));
    plc.extend_from_slice(&le32(text_offset as u32));
    plc.extend_from_slice(&le16(0));
    let mut table = Vec::new();
    table.push(0x02);
    table.extend_from_slice(&le32(plc.len() as u32));
    table.extend_from_slice(&plc);

    // fcClx / lcbClx 落在 fibRgFcLcbBlob 的第 33 项
    let blob = 0x9A_usize;
    let entry = blob + 33 * 8;
    word[entry..entry + 4].copy_from_slice(&le32(0));
    word[entry + 4..entry + 8].copy_from_slice(&le32(table.len() as u32));

    compound(&[("WordDocument", word), ("1Table", table)])
}

// ---------------------------------------------------------------- PowerPoint 固件

fn ppt_record(ver_instance: u16, kind: u16, data: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(8 + data.len());
    out.extend_from_slice(&le16(ver_instance));
    out.extend_from_slice(&le16(kind));
    out.extend_from_slice(&le32(data.len() as u32));
    out.extend_from_slice(data);
    out
}

fn ppt_container(ver_instance: u16, kind: u16, children: &[u8]) -> Vec<u8> {
    ppt_record(ver_instance, kind, children)
}

fn ppt_chars(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

fn ppt_fixture() -> Vec<u8> {
    let mut document_atom = vec![0_u8; 40];
    document_atom[0..4].copy_from_slice(&le32(5760)); // 720pt
    document_atom[4..8].copy_from_slice(&le32(4320)); // 540pt

    let mut list = Vec::new();
    for (title, body) in [("第一页标题", "第一页正文"), ("第二页标题", "第二页正文")]
    {
        list.extend(ppt_record(0x0000, 1011, &[0_u8; 20])); // SlidePersistAtom
        let mut header = vec![0_u8; 4];
        header[0..4].copy_from_slice(&le32(0)); // 标题
        list.extend(ppt_record(0x0000, 3999, &header));
        list.extend(ppt_record(0x0000, 4000, &ppt_chars(title)));
        let mut header = vec![0_u8; 4];
        header[0..4].copy_from_slice(&le32(1)); // 正文
        list.extend(ppt_record(0x0000, 3999, &header));
        list.extend(ppt_record(0x0000, 4000, &ppt_chars(body)));
    }

    let mut document = Vec::new();
    document.extend(ppt_record(0x0000, 1001, &document_atom));
    document.extend(ppt_container(0x0000, 4080, &list));
    let stream = ppt_container(0x000F, 1000, &document);
    compound(&[("PowerPoint Document", stream)])
}

fn temp_path(name: &str, bytes: &[u8]) -> TestResult<PathBuf> {
    let path = std::env::temp_dir().join(name);
    fs::write(&path, bytes)?;
    Ok(path)
}

#[test]
fn reads_legacy_xls_cells_sizes_and_merges() -> TestResult {
    let path = temp_path("jz-legacy-sample.xls", &xls_fixture())?;
    let document = parse_path(&path)?;
    assert!(matches!(document.kind, Kind::XLSX));
    assert_eq!(document.sheets.len(), 1);
    let sheet = &document.sheets[0];
    assert_eq!(sheet.name, "Sheet1");
    let text = |row: u32, column: u32| {
        sheet
            .cells
            .iter()
            .find(|cell| cell.row == row && cell.column == column)
            .map(|cell| cell.text.clone())
            .unwrap_or_default()
    };
    assert_eq!(text(0, 0), "Alpha");
    assert_eq!(text(1, 1), "中文");
    assert_eq!(text(2, 0), "42.5");
    assert_eq!(text(3, 0), "7");
    assert!((sheet.row_heights[0] - 20.0).abs() < 0.01);
    assert!(sheet.column_widths[0] > 60.0);
    assert_eq!(sheet.merges.len(), 1);
    assert_eq!(sheet.merges[0].end_row, 1);
    assert!(sheet.geometry.is_some());
    assert!(document
        .warnings
        .iter()
        .any(|warning| warning.contains("Legacy XLS")));
    let _ = fs::remove_file(path);
    Ok(())
}

#[test]
fn reads_legacy_doc_paragraphs_from_piece_table() -> TestResult {
    let path = temp_path("jz-legacy-sample.doc", &doc_fixture())?;
    let document = parse_path(&path)?;
    assert!(matches!(document.kind, Kind::DOCX));
    let paragraphs: Vec<String> = document
        .blocks
        .iter()
        .flat_map(|block| block.paragraphs.iter())
        .flat_map(|paragraph| paragraph.runs.iter())
        .map(|run| run.text.clone())
        .collect();
    assert_eq!(paragraphs, vec!["第一段".to_owned(), "第二段".to_owned()]);
    assert!(document
        .warnings
        .iter()
        .any(|warning| warning.contains("Legacy DOC")));
    let _ = fs::remove_file(path);
    Ok(())
}

#[test]
fn reads_legacy_ppt_slide_text() -> TestResult {
    let path = temp_path("jz-legacy-sample.ppt", &ppt_fixture())?;
    let document = parse_path(&path)?;
    assert!(matches!(document.kind, Kind::PPTX));
    assert_eq!(document.pages.len(), 2);
    let first: String = document.pages[0]
        .elements
        .iter()
        .flat_map(|element| element.paragraphs.iter())
        .flat_map(|paragraph| paragraph.runs.iter())
        .map(|run| run.text.as_str())
        .collect();
    assert!(first.contains("第一页标题"));
    assert!(first.contains("第一页正文"));
    assert!((document.pages[0].width - 720.0).abs() < 0.5);
    assert!((document.pages[0].height - 540.0).abs() < 0.5);
    let _ = fs::remove_file(path);
    Ok(())
}

#[test]
fn legacy_first_viewport_parses_only_the_first_sheet() -> TestResult {
    let path = temp_path("jz-legacy-viewport.xls", &xls_fixture())?;
    let document = jz_office_core::parse_path_scoped_to_json(&path, Scope::FirstViewport)?;
    let document: serde_json::Value = serde_json::from_str(&document)?;
    assert_eq!(document["sheets"].as_array().map(Vec::len), Some(1));
    let _ = fs::remove_file(path);
    Ok(())
}

#[test]
fn legacy_metadata_reports_sheet_names() -> TestResult {
    let path = temp_path("jz-legacy-metadata.xls", &xls_fixture())?;
    let json = jz_office_core::metadata_path_to_json(&path)?;
    let metadata: serde_json::Value = serde_json::from_str(&json)?;
    assert_eq!(metadata["kind"], "XLSX");
    assert_eq!(metadata["pageCount"], 1);
    assert_eq!(metadata["sheetNames"][0], "Sheet1");
    let _ = fs::remove_file(path);
    Ok(())
}

#[test]
fn truncated_compound_document_is_rejected() -> TestResult {
    let mut bytes = xls_fixture();
    bytes.truncate(200);
    let path = temp_path("jz-legacy-broken.xls", &bytes)?;
    assert!(parse_path(&path).is_err());
    let _ = fs::remove_file(path);
    Ok(())
}

// Verify that legacy documents use the same full-text index as OOXML.
#[cfg(feature = "search")]
#[test]
fn legacy_documents_are_searchable() -> TestResult {
    for (name, bytes, query) in [
        ("jz-search-legacy.doc", doc_fixture(), "第二段"),
        ("jz-search-legacy.xls", xls_fixture(), "Alpha"),
        ("jz-search-legacy.ppt", ppt_fixture(), "第二页正文"),
    ] {
        let path = temp_path(name, &bytes)?;
        let matches = jz_office_core::search_path(&path, query)?;
        assert!(!matches.is_empty(), "missing search result for {name}");
        let _ = fs::remove_file(path);
    }
    Ok(())
}
