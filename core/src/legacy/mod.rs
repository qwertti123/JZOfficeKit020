//! 旧版 Office 二进制格式（`.doc` / `.xls` / `.ppt`）支持。
//!
//! 这三种格式都是 OLE2 复合文件，内部各有一条主数据流：
//!
//! | 格式 | 主数据流 | 解析器 |
//! | --- | --- | --- |
//! | `.doc`（Word 97-2003） | `WordDocument` + `0Table` / `1Table` | [`doc`] |
//! | `.xls`（Excel 97-2003） | `Workbook` | [`xls`] |
//! | `.ppt`（PowerPoint 97-2003） | `PowerPoint Document` | [`ppt`] |
//!
//! 解析结果直接映射为现有的 DOCX / PPTX / XLSX 平台无关模型，因此滚动、缩放、翻页、
//! 切表、文本选区、搜索、无障碍与编辑等能力对旧版格式同样可用；字体、颜色、图片与
//! 复杂版式不做还原，输出会附带明确的降级告警。

pub(crate) mod cfb;
mod doc;
mod ppt;
mod xls;

use crate::metadata::Metadata;
use crate::model::{Document, Kind};
use crate::{limits, Error, Result};
use cfb::Compound;
use std::io::{Read, Seek, SeekFrom};
use std::path::Path;

/// 识别到的旧版格式
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum LegacyFormat {
    Doc,
    Xls,
    Ppt,
}

impl LegacyFormat {
    pub(crate) fn kind(self) -> Kind {
        match self {
            Self::Doc => Kind::DOCX,
            Self::Xls => Kind::XLSX,
            Self::Ppt => Kind::PPTX,
        }
    }
}

/// 读取文件头判断是否为旧版复合文件，并把读取位置复位到 0
pub(crate) fn has_legacy_signature(reader: &mut (impl Read + Seek)) -> Result<bool> {
    let mut head = [0_u8; 8];
    let read = reader.read(&mut head)?;
    reader.seek(SeekFrom::Start(0))?;
    Ok(read == head.len() && cfb::is_compound(&head))
}

/// 读取整个文件（受输入上限约束）后解析旧版文档
pub(crate) fn parse_file_path(path: &Path, scope: crate::Scope, limits: limits::ParseLimits) -> Result<Document> {
    let bytes = read_file_with_limit(path, limits.max_input_bytes)?;
    parse(bytes, path, scope)
}

/// 读取整个文件（受输入上限约束）后速读元数据
pub(crate) fn metadata_path(path: &Path) -> Result<Metadata> {
    let bytes = read_file(path)?;
    metadata(&bytes, path)
}

fn read_file(path: &Path) -> Result<Vec<u8>> {
    read_file_with_limit(path, limits::ParseLimits::default().max_input_bytes)
}

fn read_file_with_limit(path: &Path, limit: u64) -> Result<Vec<u8>> {
    let file = std::fs::File::open(path)?;
    let mut bytes = Vec::new();
    file.take(limit.saturating_add(1)).read_to_end(&mut bytes)?;
    if bytes.len() as u64 > limit {
        return Err(Error::Limit("Input exceeds the package size limit"));
    }
    Ok(bytes)
}

/// 解析旧版文档。`path` 仅用于按扩展名兜底判定格式。
pub(crate) fn parse(bytes: Vec<u8>, path: &Path, scope: crate::Scope) -> Result<Document> {
    let compound = Compound::new(bytes)?;
    let format = detect(&compound, path)?;
    match format {
        LegacyFormat::Doc => doc::parse(&compound, scope),
        LegacyFormat::Xls => xls::parse(&compound, scope),
        LegacyFormat::Ppt => ppt::parse(&compound, scope),
    }
}

/// 轻量元数据：只读取格式与页数所需的信息
pub(crate) fn metadata(bytes: &[u8], path: &Path) -> Result<Metadata> {
    let compound = Compound::new(bytes.to_vec())?;
    let format = detect(&compound, path)?;
    let mut metadata = Metadata {
        schema_version: crate::model::schema_version(),
        kind: format.kind(),
        page_count: 1,
        width: 0.0,
        height: 0.0,
        sheet_names: Vec::new(),
        warnings: vec!["Legacy binary Office format".to_owned()],
    };
    match format {
        LegacyFormat::Doc => {
            metadata.width = 595.0;
        }
        LegacyFormat::Xls => {
            let stream = workbook_stream(&compound)?;
            let mut records = xls::Records::new(&stream);
            while let Some((kind, data)) = records.next_record() {
                if kind == 0x000A {
                    break;
                }
                if kind == 0x0085 {
                    if let Some(name) = xls::sheet_name(data) {
                        metadata.sheet_names.push(name);
                    }
                }
            }
            if metadata.sheet_names.is_empty() {
                return Err(Error::Invalid("Legacy XLS workbook has no sheets"));
            }
            metadata.width = 1.0;
            metadata.page_count = u32::try_from(metadata.sheet_names.len()).unwrap_or(u32::MAX);
        }
        LegacyFormat::Ppt => {
            let stream = compound.stream("PowerPoint Document")?;
            let (width, height) = ppt::document_size(&stream);
            metadata.width = width;
            metadata.height = height;
            metadata.page_count = ppt::slide_count(&stream).max(1);
        }
    }
    Ok(metadata)
}

fn workbook_stream(compound: &Compound) -> Result<Vec<u8>> {
    if compound.has_stream("Workbook") {
        compound.stream("Workbook")
    } else if compound.has_stream("Book") {
        compound.stream("Book")
    } else {
        Err(Error::MissingPart("Workbook".to_owned()))
    }
}

/// 先按复合文件内部的流判定格式，再按扩展名兜底
fn detect(compound: &Compound, path: &Path) -> Result<LegacyFormat> {
    if compound.has_stream("WordDocument") {
        return Ok(LegacyFormat::Doc);
    }
    if compound.has_stream("Workbook") || compound.has_stream("Book") {
        return Ok(LegacyFormat::Xls);
    }
    if compound.has_stream("PowerPoint Document") {
        return Ok(LegacyFormat::Ppt);
    }
    let extension = path
        .extension()
        .and_then(|value| value.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    match extension.as_str() {
        "doc" => Ok(LegacyFormat::Doc),
        "xls" => Ok(LegacyFormat::Xls),
        "ppt" => Ok(LegacyFormat::Ppt),
        _ => Err(Error::Invalid(
            "Unsupported legacy compound document (expected DOC, XLS or PPT)",
        )),
    }
}

// Legacy parsers use bounded budgets independently of the OOXML package limits.
struct LegacyBudget {
    max_sheets: usize, max_shared_strings: usize, max_rows: usize,
    max_columns: usize, max_cells: usize, max_merges: usize,
    max_slides: usize, max_docx_blocks: usize, max_text_bytes: usize,
    max_part_bytes: u64,
}
fn budget() -> LegacyBudget {
    let limits = limits::ParseLimits::default();
    LegacyBudget {
        max_sheets: usize::MAX, max_shared_strings: usize::MAX,
        max_rows: limits.max_sheet_rows as usize, max_columns: limits.max_sheet_columns as usize,
        max_cells: usize::MAX, max_merges: usize::MAX, max_slides: usize::MAX,
        max_docx_blocks: usize::MAX, max_text_bytes: usize::MAX,
        max_part_bytes: limits.max_input_bytes,
    }
}
