//! 旧版 Word（Word 97-2003，`.doc`）文档解析。
//!
//! Word 97 起的正文不再是一段连续字符串，而是由 `Clx`（分片表）描述的若干「分片」：
//! 每一片给出字符位置区间、在 `WordDocument` 流中的偏移，以及是否使用压缩（单字节）编码。
//! 本模块按 FIB → Clx → 分片取回正文，再按段落标记切分为 DOCX 模型中的正文块。
//!
//! 字符格式（加粗、字号、颜色）与图片、表格结构不做还原，整篇以统一字号的纯文本流呈现，
//! 因此渲染、搜索、复制、编辑等能力与 DOCX 完全一致。

use crate::legacy::cfb::Compound;
use crate::limits;
use crate::model::{Document, Element, Kind, Paragraph, Run};
use crate::{Error, Result};

/// Word 默认页面尺寸（A4）与页边距（点）
const PAGE_WIDTH: f32 = 595.0;
const PAGE_HEIGHT: f32 = 842.0;
const MARGIN: f32 = 72.0;

/// FIB 中 `fibRgFcLcb97` 里 `fcClx` 的序号（每项 8 字节：fc u32 + lcb u32）
const FC_CLX_INDEX: usize = 33;

/// 解析整份 `.doc`
pub(crate) fn parse(compound: &Compound, scope: crate::Scope) -> Result<Document> {
    let word = compound.stream("WordDocument")?;
    if word.len() < 0x22 {
        return Err(Error::Invalid("Truncated Word document stream"));
    }
    let mut document = Document::new(Kind::DOCX);
    document.width = PAGE_WIDTH;
    document.page_height = PAGE_HEIGHT;
    document.margin_top = MARGIN;
    document.margin_bottom = MARGIN;
    document.margin_left = MARGIN;
    document.margin_right = MARGIN;
    document.warn(
        "Legacy DOC files are rendered as plain text: character formatting, images and tables are not preserved.",
    );

    let text = if let Some(table_name) = table_stream_name(&word) {
        match compound.stream(table_name) {
            Ok(table) => piece_table_text(&word, &table).unwrap_or_else(|_| raw_text(&word)),
            Err(_) => raw_text(&word),
        }
    } else {
        raw_text(&word)
    };

    let content_width = (PAGE_WIDTH - MARGIN * 2.0).max(1.0);
    let max_blocks = limits::current().max_docx_blocks;
    let mut truncated = false;
    for paragraph in split_paragraphs(&text) {
        if document.blocks.len() >= max_blocks {
            truncated = true;
            break;
        }
        if paragraph.is_empty() {
            continue;
        }
        document.blocks.push(Element {
            width: content_width,
            padding: 0.0,
            paragraphs: vec![Paragraph {
                runs: vec![Run {
                    text: paragraph,
                    size: 11.0,
                    ..Run::default()
                }],
                ..Paragraph::default()
            }],
            ..Element::default()
        });
    }
    if truncated {
        document.warn("Legacy DOC exceeds the document block budget; remaining text is truncated");
    }
    if document.blocks.is_empty() {
        document.warn("Legacy DOC has no readable body text");
    }
    if scope == crate::Scope::FirstViewport && document.blocks.len() > 40 {
        document.blocks.truncate(40);
    }
    Ok(document)
}

/// 依据 FIB 的 `fWhichTblStm` 判断表流名字（`0Table` / `1Table`）
fn table_stream_name(word: &[u8]) -> Option<&'static str> {
    let flags = u16::from_le_bytes([*word.get(0x0A)?, *word.get(0x0B)?]);
    Some(if flags & 0x0200 != 0 {
        "1Table"
    } else {
        "0Table"
    })
}

/// 读取 FIB 中的 Clx 位置：csw/fibRgW → cslw/fibRgLw → cbRgFcLcb → fibRgFcLcbBlob
fn clx_offset(word: &[u8]) -> Option<(usize, usize)> {
    let csw = u16::from_le_bytes([*word.get(0x20)?, *word.get(0x21)?]) as usize;
    let mut offset = 0x22 + csw * 2;
    let cslw = u16::from_le_bytes([*word.get(offset)?, *word.get(offset + 1)?]) as usize;
    offset += 2 + cslw * 4;
    let cb_rg_fc_lcb = u16::from_le_bytes([*word.get(offset)?, *word.get(offset + 1)?]) as usize;
    offset += 2;
    if cb_rg_fc_lcb <= FC_CLX_INDEX {
        return None;
    }
    let entry = offset + FC_CLX_INDEX * 8;
    let fc = u32::from_le_bytes(word.get(entry..entry + 4)?.try_into().ok()?) as usize;
    let lcb = u32::from_le_bytes(word.get(entry + 4..entry + 8)?.try_into().ok()?) as usize;
    if lcb == 0 {
        return None;
    }
    Some((fc, lcb))
}

/// 按分片表取回正文
fn piece_table_text(word: &[u8], table: &[u8]) -> Result<String> {
    let (fc, lcb) = clx_offset(word).ok_or(Error::Invalid("Missing Word piece table"))?;
    let clx = table
        .get(fc..fc.saturating_add(lcb))
        .ok_or(Error::Invalid("Truncated Word piece table"))?;
    let mut offset = 0_usize;
    while offset < clx.len() {
        match clx[offset] {
            // Prc：格式化的属性列表，预览不使用
            0x01 => {
                let size = u16::from_le_bytes([clx[offset + 1], clx[offset + 2]]) as usize;
                offset += 3 + size;
            }
            // Pcdt：分片表本体
            0x02 => {
                let size = u32::from_le_bytes([
                    clx[offset + 1],
                    clx[offset + 2],
                    clx[offset + 3],
                    clx[offset + 4],
                ]) as usize;
                let plc = clx
                    .get(offset + 5..offset + 5 + size)
                    .ok_or(Error::Invalid("Truncated Word piece descriptor"))?;
                return pieces_to_text(word, plc);
            }
            _ => break,
        }
    }
    Err(Error::Invalid("Unsupported Word piece table"))
}

fn pieces_to_text(word: &[u8], plc: &[u8]) -> Result<String> {
    if plc.len() < 16 {
        return Err(Error::Invalid("Truncated Word piece descriptor"));
    }
    let count = (plc.len() - 4) / 12;
    let mut text = String::new();
    let max_bytes = limits::current().max_text_bytes as u64;
    for index in 0..count {
        let cp_start = read_u32(plc, index * 4)?;
        let cp_end = read_u32(plc, (index + 1) * 4)?;
        if cp_end <= cp_start {
            continue;
        }
        let pcd = (count + 1) * 4 + index * 8;
        let fc_raw = read_u32(plc, pcd + 2)?;
        let length = (cp_end - cp_start) as usize;
        let compressed = fc_raw & 0x4000_0000 != 0;
        let fc = if compressed {
            ((fc_raw & 0x3FFF_FFFF) / 2) as usize
        } else {
            (fc_raw & 0x3FFF_FFFF) as usize
        };
        let bytes = if compressed {
            length
        } else {
            length.saturating_mul(2)
        };
        let slice = match word.get(fc..fc.saturating_add(bytes)) {
            Some(slice) => slice,
            None => break,
        };
        if compressed {
            text.extend(slice.iter().copied().map(decode_single_byte));
        } else {
            let units: Vec<u16> = slice
                .as_chunks::<2>()
                .0
                .iter()
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect();
            text.push_str(&String::from_utf16_lossy(&units));
        }
        if text.len() as u64 > max_bytes {
            break;
        }
    }
    Ok(text)
}

/// 无法解析分片表时的兜底：FIB 里记录的 fcMin..fcMac 直接当正文
fn raw_text(word: &[u8]) -> String {
    let fc_min = read_u32(word, 0x18).unwrap_or(0) as usize;
    let fc_mac = read_u32(word, 0x1C).unwrap_or(0) as usize;
    let end = fc_mac.min(word.len());
    if fc_min >= end {
        return String::new();
    }
    let slice = &word[fc_min..end];
    // 判定 UTF-16：偶数字节上存在 UTF-16 段落/制表标记，或零字节占比高
    let utf16_markers = slice.as_chunks::<2>().0.iter().any(|pair| {
        matches!(
            u16::from_le_bytes([pair[0], pair[1]]),
            0x000D | 0x0007 | 0x000C
        )
    });
    let zeros = slice.iter().filter(|byte| **byte == 0).count();
    if utf16_markers || zeros * 3 > slice.len() {
        let units: Vec<u16> = slice
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect();
        String::from_utf16_lossy(&units)
    } else {
        slice.iter().copied().map(decode_single_byte).collect()
    }
}

/// 把 Word 正文的控制字符转换为段落文本
fn split_paragraphs(text: &str) -> Vec<String> {
    let mut paragraphs = Vec::new();
    let mut current = String::new();
    // 域（field）状态：0 普通、1 域指令（丢弃）、2 域结果（保留）
    let mut field = 0_u8;
    for ch in text.chars() {
        match ch {
            // 段落标记、分页符与表格行结束都切段；表格单元格内的 0x07 用制表符连接
            '\r' | '\u{000C}' => {
                paragraphs.push(std::mem::take(&mut current).trim_end().to_owned());
            }
            '\u{0007}' => {
                if field != 1 {
                    current.push('\t');
                }
            }
            '\u{0013}' => field = 1,
            '\u{0014}' => {
                if field == 1 {
                    field = 2;
                }
            }
            '\u{0015}' => field = 0,
            '\u{000B}' => {
                if field != 1 {
                    current.push(' ');
                }
            }
            '\u{001E}' | '\u{001F}' | '\u{0001}' | '\u{0002}' | '\u{0005}' | '\u{0008}' => (),
            _ => {
                if field != 1 && !ch.is_control() {
                    current.push(ch);
                }
            }
        }
    }
    if !current.trim_end().is_empty() {
        paragraphs.push(current.trim_end().to_owned());
    }
    paragraphs
}

fn read_u32(data: &[u8], offset: usize) -> Result<u32> {
    let slice = data
        .get(offset..offset + 4)
        .ok_or(Error::Invalid("Truncated Word structure"))?;
    Ok(u32::from_le_bytes([slice[0], slice[1], slice[2], slice[3]]))
}

/// Word 97 压缩字符按 cp1252 解释
fn decode_single_byte(byte: u8) -> char {
    const HIGH: [char; 32] = [
        '\u{20AC}', '\u{FFFD}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}', '\u{2020}',
        '\u{2021}', '\u{02C6}', '\u{2030}', '\u{0160}', '\u{2039}', '\u{0152}', '\u{FFFD}',
        '\u{017D}', '\u{FFFD}', '\u{FFFD}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}',
        '\u{2022}', '\u{2013}', '\u{2014}', '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}',
        '\u{0153}', '\u{FFFD}', '\u{017E}', '\u{0178}',
    ];
    if (0x80..=0x9F).contains(&byte) {
        HIGH[(byte - 0x80) as usize]
    } else {
        char::from(byte)
    }
}
