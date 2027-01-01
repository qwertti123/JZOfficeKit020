//! 旧版 PowerPoint（PowerPoint 97-2003，`.ppt`）演示文稿解析。
//!
//! `.ppt` 的文本并不在形状几何记录里，而是集中在 `SlideListWithText`（记录类型 4080）中：
//! 每个 `SlidePersistAtom` 开始一张幻灯片，随后是若干 `TextHeaderAtom`＋`TextCharsAtom`
//! （Unicode）或 `TextBytesAtom`（单字节）组成的文本组。本模块按这个顺序还原每页文字，
//! 再以「标题在上、正文依次向下」的简化版式生成 PPTX 模型。
//!
//! 图形、图片、母版样式与动画不做还原，因此输出是文字版预览。

use crate::legacy::cfb::Compound;
use crate::model::{Document, Element, Kind, Page, Paragraph, Run};
use crate::{Error, Result};

const REC_DOCUMENT: u16 = 1000;
const REC_DOCUMENT_ATOM: u16 = 1001;
const REC_SLIDE: u16 = 1006;
const REC_SLIDE_PERSIST_ATOM: u16 = 1011;
const REC_TEXT_HEADER_ATOM: u16 = 3999;
const REC_TEXT_CHARS_ATOM: u16 = 4000;
const REC_TEXT_BYTES_ATOM: u16 = 4008;
const REC_SLIDE_LIST_WITH_TEXT: u16 = 4080;

/// PowerPoint 内部长度单位：1/576 英寸，1 点 = 8 个单位
const UNITS_PER_POINT: f32 = 8.0;
/// 默认 4:3 幻灯片尺寸（点）
const DEFAULT_WIDTH: f32 = 720.0;
const DEFAULT_HEIGHT: f32 = 540.0;
/// 记录树的最大嵌套深度与最大记录条数
const MAX_DEPTH: usize = 8;
const MAX_RECORDS: usize = 2_000_000;

/// 一条文本：`kind` 为 TextHeaderAtom 声明的文本类型（0/6 为标题，1/2 为正文）
struct TextBlock {
    kind: u32,
    text: String,
}

/// 一张幻灯片的文本组
#[derive(Default)]
struct SlideText {
    blocks: Vec<TextBlock>,
}

/// 解析整份 `.ppt`
pub(crate) fn parse(compound: &Compound, scope: crate::Scope) -> Result<Document> {
    let stream = compound.stream("PowerPoint Document")?;
    let mut document = Document::new(Kind::PPTX);
    document.warn(
        "Legacy PPT files are rendered as text only: shapes, images and master styles are not preserved.",
    );

    let (width, height) = document_size(&stream);
    let mut slides: Vec<SlideText> = Vec::new();
    collect_slides(&stream, 0, stream.len(), 0, &mut slides)?;
    if slides.is_empty() {
        // 少数 .ppt（导出工具生成、结构被重排，或只保存了文本流）里找不到 SlidePersistAtom，
        // 但整条 PowerPoint Document 流中的 TextCharsAtom 仍然可读：此时退化为逐页文本版，
        // 保证「至少能看内容」，而不是直接报错。
        slides = text_only_slides(&stream);
        if slides.is_empty() {
            return Err(Error::Invalid(
                "Legacy PPT has no readable text: the file may be a PowerPoint 4.0/95 presentation, an empty deck, or password protected",
            ));
        }
        document.warn(
            "Legacy PPT slide structure was unreadable; the text is shown as a page-by-page dump instead.",
        );
    }
    let budget = crate::limits::current().max_slides;
    if slides.len() > budget {
        document.warn("Legacy PPT exceeds the slide budget; remaining slides are truncated");
        slides.truncate(budget);
    }

    let first_viewport = scope == crate::Scope::FirstViewport;
    for slide in slides {
        if first_viewport && !document.pages.is_empty() {
            document.pages.push(Page {
                width,
                height,
                background: 0xffffffff,
                elements: Vec::new(),
            });
            continue;
        }
        document.pages.push(render_slide(&slide, width, height));
    }
    Ok(document)
}

/// 从 `DocumentAtom`（1001）读取幻灯片尺寸；缺失时回落到 4:3
pub(super) fn document_size(stream: &[u8]) -> (f32, f32) {
    let mut offset = 0_usize;
    while offset + 8 <= stream.len() {
        let kind = u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]);
        let len = u32::from_le_bytes([
            stream[offset + 4],
            stream[offset + 5],
            stream[offset + 6],
            stream[offset + 7],
        ]) as usize;
        let data_start = offset + 8;
        if kind == REC_DOCUMENT_ATOM && data_start + 8 <= stream.len() {
            let cx = u32::from_le_bytes([
                stream[data_start],
                stream[data_start + 1],
                stream[data_start + 2],
                stream[data_start + 3],
            ]) as f32;
            let cy = u32::from_le_bytes([
                stream[data_start + 4],
                stream[data_start + 5],
                stream[data_start + 6],
                stream[data_start + 7],
            ]) as f32;
            let width = cx / UNITS_PER_POINT;
            let height = cy / UNITS_PER_POINT;
            if (100.0..=10_000.0).contains(&width) && (100.0..=10_000.0).contains(&height) {
                return (width, height);
            }
            break;
        }
        if len == 0 {
            break;
        }
        offset = data_start.saturating_add(len);
    }
    (DEFAULT_WIDTH, DEFAULT_HEIGHT)
}

/// 统计幻灯片数量（每个 SlidePersistAtom 对应一页），供元数据速读使用
pub(super) fn slide_count(stream: &[u8]) -> u32 {
    let mut slides = Vec::new();
    let _ = collect_slides(stream, 0, stream.len(), 0, &mut slides);
    if slides.is_empty() {
        slides = text_only_slides(stream);
    }
    u32::try_from(slides.len()).unwrap_or(u32::MAX)
}

/// 一页文本版最多容纳的行数，避免单页元素过多
const TEXT_ONLY_LINES_PER_PAGE: usize = 24;

/// 兜底：幻灯片结构不可用时，把整条流里所有文本原子按出现顺序收集并分页
fn text_only_slides(stream: &[u8]) -> Vec<SlideText> {
    let mut texts: Vec<String> = Vec::new();
    collect_text_atoms(stream, 0, stream.len(), 0, &mut texts);
    let mut lines: Vec<String> = Vec::new();
    for text in texts {
        for line in text.split(['\r', '\u{000B}', '\n']) {
            let trimmed = line.trim();
            if !trimmed.is_empty() {
                lines.push(trimmed.to_owned());
            }
        }
    }
    let budget = crate::limits::current().max_slides.saturating_mul(TEXT_ONLY_LINES_PER_PAGE);
    if lines.len() > budget {
        lines.truncate(budget);
    }
    lines
        .chunks(TEXT_ONLY_LINES_PER_PAGE)
        .map(|chunk| {
            let mut slide = SlideText::default();
            for (index, line) in chunk.iter().enumerate() {
                slide.blocks.push(TextBlock {
                    // 每组第一行当标题，其余当正文，沿用简化版式的层级观感
                    kind: if index == 0 { 0 } else { 1 },
                    text: line.clone(),
                });
            }
            slide
        })
        .collect()
}

/// 递归收集文本原子；比 [`collect_slides`] 更宽松：任何看起来像容器的记录都会被展开
fn collect_text_atoms(data: &[u8], start: usize, end: usize, depth: usize, out: &mut Vec<String>) {
    if depth > MAX_DEPTH {
        return;
    }
    let end = end.min(data.len());
    let mut offset = start;
    let mut count = 0_usize;
    while offset + 8 <= end {
        count += 1;
        if count > MAX_RECORDS {
            return;
        }
        let kind = u16::from_le_bytes([data[offset + 2], data[offset + 3]]);
        let len = u32::from_le_bytes([
            data[offset + 4],
            data[offset + 5],
            data[offset + 6],
            data[offset + 7],
        ]) as usize;
        let data_start = offset + 8;
        let data_end = data_start.saturating_add(len).min(end);
        let payload = &data[data_start.min(end)..data_end];
        match kind {
            REC_TEXT_CHARS_ATOM => {
                if let Some(text) = decode_utf16(payload) {
                    out.push(text);
                }
            }
            REC_TEXT_BYTES_ATOM => {
                let text: String = payload.iter().copied().map(decode_single_byte).collect();
                out.push(text);
            }
            _ => {
                if is_text_container(kind) {
                    collect_text_atoms(data, data_start, data_end, depth + 1, out);
                }
            }
        }
        if len == 0 {
            break;
        }
        offset = data_start.saturating_add(len);
    }
}

/// 兜底扫描时可展开的记录：正文/幻灯片/备注/大纲等容器
fn is_text_container(kind: u16) -> bool {
    matches!(
        kind,
        REC_DOCUMENT | REC_SLIDE | REC_SLIDE_LIST_WITH_TEXT | 1008 | 1009 | 1010 | 1012 | 1013
    )
}

/// 遍历记录树，收集 `SlideListWithText` 中的文本组
fn collect_slides(
    data: &[u8],
    start: usize,
    end: usize,
    depth: usize,
    slides: &mut Vec<SlideText>,
) -> Result<()> {
    if depth > MAX_DEPTH {
        return Ok(());
    }
    let mut offset = start;
    let mut count = 0_usize;
    let end = end.min(data.len());
    while offset + 8 <= end {
        count += 1;
        if count > MAX_RECORDS {
            return Err(Error::Limit("Legacy PPT has too many records"));
        }
        let header = u16::from_le_bytes([data[offset], data[offset + 1]]);
        let instance = u32::from(header & 0x000F);
        let kind = u16::from_le_bytes([data[offset + 2], data[offset + 3]]);
        let len = u32::from_le_bytes([
            data[offset + 4],
            data[offset + 5],
            data[offset + 6],
            data[offset + 7],
        ]) as usize;
        let data_start = offset + 8;
        let data_end = data_start.saturating_add(len).min(end);
        if kind == REC_SLIDE_LIST_WITH_TEXT && instance == 0 {
            read_slide_list(data, data_start, data_end, slides);
        } else if is_container(kind) {
            collect_slides(data, data_start, data_end, depth + 1, slides)?;
        }
        if len == 0 {
            break;
        }
        offset = data_start.saturating_add(len);
    }
    Ok(())
}

fn is_container(kind: u16) -> bool {
    matches!(kind, REC_DOCUMENT | REC_SLIDE | REC_SLIDE_LIST_WITH_TEXT)
}

/// 解析一条 `SlideListWithText` 的子记录
fn read_slide_list(data: &[u8], start: usize, end: usize, slides: &mut Vec<SlideText>) {
    let mut offset = start;
    let mut text_kind = 1_u32;
    let end = end.min(data.len());
    while offset + 8 <= end {
        let kind = u16::from_le_bytes([data[offset + 2], data[offset + 3]]);
        let len = u32::from_le_bytes([
            data[offset + 4],
            data[offset + 5],
            data[offset + 6],
            data[offset + 7],
        ]) as usize;
        let data_start = offset + 8;
        let data_end = data_start.saturating_add(len).min(end);
        let payload = &data[data_start.min(end)..data_end];
        match kind {
            REC_SLIDE_PERSIST_ATOM => slides.push(SlideText::default()),
            REC_TEXT_HEADER_ATOM => {
                if payload.len() >= 4 {
                    text_kind =
                        u32::from_le_bytes([payload[0], payload[1], payload[2], payload[3]]);
                }
            }
            REC_TEXT_CHARS_ATOM => {
                if let Some(text) = decode_utf16(payload) {
                    push_block(slides, text_kind, text);
                }
            }
            REC_TEXT_BYTES_ATOM => {
                let text: String = payload.iter().copied().map(decode_single_byte).collect();
                push_block(slides, text_kind, text);
            }
            _ => (),
        }
        if len == 0 {
            break;
        }
        offset = data_start.saturating_add(len);
    }
}

fn push_block(slides: &mut [SlideText], kind: u32, text: String) {
    let Some(slide) = slides.last_mut() else {
        return;
    };
    if text.trim().is_empty() {
        return;
    }
    slide.blocks.push(TextBlock { kind, text });
}

fn decode_utf16(payload: &[u8]) -> Option<String> {
    if payload.is_empty() {
        return None;
    }
    let units: Vec<u16> = payload
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
        .collect();
    Some(String::from_utf16_lossy(&units))
}

/// 把一张幻灯片的文字排成简化版式：标题在上，正文依次向下堆叠
fn render_slide(slide: &SlideText, width: f32, height: f32) -> Page {
    let mut page = Page {
        width,
        height,
        background: 0xffffffff,
        elements: Vec::new(),
    };
    let margin = (width * 0.06).clamp(24.0, 60.0);
    let content_width = (width - margin * 2.0).max(48.0);
    let title_size = (height * 0.055).clamp(20.0, 40.0);
    let body_size = (height * 0.03).clamp(12.0, 22.0);
    let line_height = body_size * 1.5;

    let mut y = margin;
    // 标题：TextHeaderAtom 的 0（标题）与 6（居中标题）
    let mut title_taken = false;
    for block in &slide.blocks {
        let is_title = !title_taken && (block.kind == 0 || block.kind == 6);
        if is_title {
            title_taken = true;
        }
        let size = if is_title { title_size } else { body_size };
        let paragraphs = text_paragraphs(&block.text, size);
        let lines: f32 = paragraphs
            .iter()
            .map(|paragraph| {
                paragraph
                    .runs
                    .iter()
                    .map(|run| run.text.len())
                    .sum::<usize>() as f32
            })
            .sum();
        let estimated_lines = (lines / (content_width / (size * 0.55)).max(1.0))
            .ceil()
            .max(1.0);
        let block_height = estimated_lines * size * 1.5 + 6.0;
        if y + block_height > height - margin * 0.5 {
            break;
        }
        page.elements.push(Element {
            kind: crate::model::ElementType::TEXT,
            x: margin,
            y,
            width: content_width,
            height: block_height,
            text_wrap: true,
            padding: 0.0,
            paragraphs,
            ..Element::default()
        });
        y += block_height + if is_title { line_height * 0.4 } else { 6.0 };
    }
    if page.elements.is_empty() {
        // 没有标题也没有正文时保留一张空白页，页数与源文件一致
        page.elements.clear();
    }
    page
}

fn text_paragraphs(text: &str, size: f32) -> Vec<Paragraph> {
    text.split(['\r', '\u{000B}'])
        .map(str::trim)
        .filter(|line| !line.is_empty())
        .map(|line| Paragraph {
            runs: vec![Run {
                text: line.to_owned(),
                size,
                ..Run::default()
            }],
            ..Paragraph::default()
        })
        .collect()
}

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
