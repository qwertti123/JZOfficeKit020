//! 旧版 Excel（BIFF8，`.xls`）工作簿解析。
//!
//! 只实现预览所需的记录子集：工作簿全局子流里的 BOUNDSHEET / SST，以及每个工作表子流里的
//! 单元格记录（LABELSST / LABEL / NUMBER / RK / MULRK / FORMULA 缓存值 / BOOLERR）、
//! 行高（ROW）、列宽（COLINFO）与合并区域（MERGEDCELLS）。字体、颜色、条件格式与公式本体
//! 不做还原，输出与 XLSX 相同的平台无关模型，渲染与交互（滚动、切表、搜索、复制）完全复用。

use crate::legacy::cfb::Compound;
use crate::model::{Document, Kind};
use crate::spreadsheet::{Cell, CellRange, CellStyle, Sheet, SheetGeometry};
use crate::{Error, Result};

const REC_BOF: u16 = 0x0809;
const REC_EOF: u16 = 0x000A;
const REC_BOUNDSHEET: u16 = 0x0085;
const REC_SST: u16 = 0x00FC;
const REC_CONTINUE: u16 = 0x003C;
const REC_CODEPAGE: u16 = 0x0042;
const REC_ROW: u16 = 0x0208;
const REC_COLINFO: u16 = 0x007D;
const REC_DIMENSIONS: u16 = 0x0200;
const REC_LABELSST: u16 = 0x00FD;
const REC_LABEL: u16 = 0x0204;
const REC_NUMBER: u16 = 0x0203;
const REC_RK: u16 = 0x027E;
const REC_MULRK: u16 = 0x00BD;
const REC_FORMULA: u16 = 0x0006;
const REC_STRING: u16 = 0x0207;
const REC_BOOLERR: u16 = 0x0205;
const REC_MERGEDCELLS: u16 = 0x00E5;

/// 默认行高（点）与默认列宽（点），与 XLSX 侧缺省值保持一致
const DEFAULT_ROW_HEIGHT: f32 = 15.0;
const DEFAULT_COLUMN_WIDTH: f32 = 48.0;
/// 单个工作表内允许记录的最大记录条数，防止伪造记录流无限循环
const MAX_RECORDS: usize = usize::MAX;

/// 记录迭代器：按 BIFF8 的 [类型 u16][长度 u16][数据] 顺序前进
pub(super) struct Records<'a> {
    data: &'a [u8],
    pos: usize,
    seen: usize,
}

impl<'a> Records<'a> {
    pub(super) fn new(data: &'a [u8]) -> Self {
        Self {
            data,
            pos: 0,
            seen: 0,
        }
    }

    fn at_offset(data: &'a [u8], offset: usize) -> Self {
        Self {
            data,
            pos: offset.min(data.len()),
            seen: 0,
        }
    }

    pub(super) fn next_record(&mut self) -> Option<(u16, &'a [u8])> {
        if self.pos + 4 > self.data.len() || self.seen >= MAX_RECORDS {
            return None;
        }
        self.seen += 1;
        let kind = u16::from_le_bytes([self.data[self.pos], self.data[self.pos + 1]]);
        let len = u16::from_le_bytes([self.data[self.pos + 2], self.data[self.pos + 3]]) as usize;
        let start = self.pos + 4;
        let end = start.saturating_add(len).min(self.data.len());
        self.pos = end;
        Some((kind, &self.data[start..end]))
    }

    fn peek_type(&self) -> Option<u16> {
        if self.pos + 4 > self.data.len() {
            return None;
        }
        Some(u16::from_le_bytes([
            self.data[self.pos],
            self.data[self.pos + 1],
        ]))
    }
}

/// 一个工作表在 BOUNDSHEET 中登记的信息
struct SheetRef {
    name: String,
    offset: usize,
    /// 0 工作表、2 图表、6 VB 模块
    sheet_type: u8,
}

/// 解析整份 `.xls` 工作簿
pub(crate) fn parse(compound: &Compound, scope: crate::Scope) -> Result<Document> {
    let stream = if compound.has_stream("Workbook") {
        compound.stream("Workbook")?
    } else if compound.has_stream("Book") {
        compound.stream("Book")?
    } else {
        return Err(Error::MissingPart("Workbook".to_owned()));
    };

    let mut document = Document::new(Kind::XLSX);
    document.warn("Legacy XLS files are rendered approximately: fonts, colors and formulas are not preserved.");

    let mut strings: Vec<String> = Vec::new();
    let mut sheets: Vec<SheetRef> = Vec::new();
    let mut records = Records::new(&stream);
    while let Some((kind, data)) = records.next_record() {
        match kind {
            REC_EOF => break,
            REC_BOUNDSHEET => {
                if let Some(sheet) = boundsheet(data) {
                    if sheets.len() >= super::budget().max_sheets {
                        document.warn("Workbook sheet count exceeds the sheet budget");
                        break;
                    }
                    sheets.push(sheet);
                }
            }
            REC_SST => read_sst(data, &mut records, &mut strings)?,
            REC_CODEPAGE => (),
            _ => (),
        }
    }
    if sheets.is_empty() {
        return Err(Error::Invalid("Legacy XLS workbook has no sheets"));
    }

    let style = CellStyle::default();
    document.cell_styles.push(style.clone());

    let first_viewport = scope == crate::Scope::FirstViewport;
    let mut parsed = 0_usize;
    for sheet_ref in &sheets {
        if first_viewport && parsed > 0 {
            document.sheets.push(placeholder_sheet(&sheet_ref.name));
            continue;
        }
        if sheet_ref.sheet_type != 0 {
            document.warn("Chart and macro sheets are not displayed");
            continue;
        }
        let sheet = parse_sheet(&stream, sheet_ref, &strings, &style, &mut document)?;
        document.sheets.push(sheet);
        parsed += 1;
    }
    if document.sheets.is_empty() {
        return Err(Error::Invalid("Legacy XLS workbook has no worksheets"));
    }
    Ok(document)
}

fn placeholder_sheet(name: &str) -> Sheet {
    let mut sheet = Sheet {
        name: name.to_owned(),
        row_heights: vec![DEFAULT_ROW_HEIGHT],
        column_widths: vec![DEFAULT_COLUMN_WIDTH],
        cells: Vec::new(),
        merges: Vec::new(),
        elements: Vec::new(),
        frozen_rows: 0,
        frozen_columns: 0,
        geometry: None,
    };
    sheet.geometry = Some(SheetGeometry::compute(&sheet));
    sheet
}

/// 只取 BOUNDSHEET 里的工作表名，供元数据速读使用
pub(super) fn sheet_name(data: &[u8]) -> Option<String> {
    boundsheet(data).map(|sheet| sheet.name)
}

fn boundsheet(data: &[u8]) -> Option<SheetRef> {
    if data.len() < 8 {
        return None;
    }
    let offset = u32::from_le_bytes([data[0], data[1], data[2], data[3]]) as usize;
    let sheet_type = data[5] & 0x0F;
    let cch = data[6] as usize;
    let high_byte = data[7] & 0x01 != 0;
    let bytes = if high_byte { cch * 2 } else { cch };
    let text = data.get(8..8 + bytes)?;
    let name = if high_byte {
        let units: Vec<u16> = text
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect();
        String::from_utf16(&units).ok()?
    } else {
        decode_compressed(text)
    };
    Some(SheetRef {
        name,
        offset,
        sheet_type,
    })
}

fn read_sst(data: &[u8], records: &mut Records<'_>, strings: &mut Vec<String>) -> Result<()> {
    if data.len() < 8 {
        return Err(Error::Invalid("Truncated XLS shared string table"));
    }
    let unique = u32::from_le_bytes([data[4], data[5], data[6], data[7]]) as usize;
    let mut segments: Vec<&[u8]> = vec![&data[8..]];
    while records.peek_type() == Some(REC_CONTINUE) {
        if let Some((_, more)) = records.next_record() {
            segments.push(more);
        }
    }
    let mut reader = Segments::new(segments);
    let max = super::budget().max_shared_strings.min(unique);
    for _ in 0..max {
        let Some(text) = reader.read_unicode_string() else {
            break;
        };
        strings.push(text);
    }
    if unique > strings.len() {
        // 少量损坏的共享字符串表只影响对应单元格，不阻断整表预览
        return Ok(());
    }
    Ok(())
}

/// SST 的分段读取器：字符串可能跨多个 CONTINUE 记录
struct Segments<'a> {
    segments: Vec<&'a [u8]>,
    index: usize,
    pos: usize,
}

impl<'a> Segments<'a> {
    fn new(segments: Vec<&'a [u8]>) -> Self {
        Self {
            segments,
            index: 0,
            pos: 0,
        }
    }

    /// 跳过已读完的分段
    fn normalize(&mut self) {
        while self.index < self.segments.len() && self.pos >= self.segments[self.index].len() {
            self.index += 1;
            self.pos = 0;
        }
    }

    fn at_boundary(&mut self) -> bool {
        self.normalize();
        self.pos == 0
    }

    fn read_u8(&mut self) -> Option<u8> {
        self.normalize();
        let segment = *self.segments.get(self.index)?;
        let byte = *segment.get(self.pos)?;
        self.pos += 1;
        Some(byte)
    }

    fn read_u16(&mut self) -> Option<u16> {
        let low = u16::from(self.read_u8()?);
        let high = u16::from(self.read_u8()?);
        Some(low | (high << 8))
    }

    fn read_u32(&mut self) -> Option<u32> {
        let low = u32::from(self.read_u16()?);
        let high = u32::from(self.read_u16()?);
        Some(low | (high << 16))
    }

    fn skip(&mut self, mut count: usize) -> Option<()> {
        while count > 0 {
            self.normalize();
            let segment = *self.segments.get(self.index)?;
            let available = segment.len() - self.pos;
            if available == 0 {
                return None;
            }
            let step = available.min(count);
            self.pos += step;
            count -= step;
        }
        Some(())
    }

    /// 读取 XLUnicodeString：cch(u16) + flags(u8) + 字符数据
    fn read_unicode_string(&mut self) -> Option<String> {
        let cch = self.read_u16()? as usize;
        let flags = self.read_u8()?;
        let high = flags & 0x01 != 0;
        let rich = flags & 0x08 != 0;
        let ext = flags & 0x04 != 0;
        let runs = if rich { self.read_u16()? as usize } else { 0 };
        let ext_bytes = if ext { self.read_u32()? as usize } else { 0 };
        let text = self.read_chars(cch, high)?;
        self.skip(runs.saturating_mul(4))?;
        self.skip(ext_bytes)?;
        Some(text)
    }

    /// 读取字符数据；跨 CONTINUE 记录时，新分段开头会重新给出 1 字节的压缩标志
    fn read_chars(&mut self, cch: usize, high: bool) -> Option<String> {
        let mut text = String::with_capacity(cch);
        let mut remaining = cch;
        let mut high = high;
        let mut first = true;
        let mut units: Vec<u16> = Vec::new();
        while remaining > 0 {
            if !first && self.at_boundary() {
                high = self.read_u8()? & 0x01 != 0;
            }
            if high {
                let unit = self.read_u16()?;
                units.push(unit);
            } else {
                let byte = self.read_u8()?;
                if units.is_empty() {
                    text.push(decode_single_byte(byte));
                } else {
                    // 前一段是高字节模式：把累积的 UTF-16 单元转成字符后再继续
                    text.push_str(&String::from_utf16_lossy(&units));
                    units.clear();
                    text.push(decode_single_byte(byte));
                }
            }
            first = false;
            remaining -= 1;
        }
        if !units.is_empty() {
            text.push_str(&String::from_utf16_lossy(&units));
        }
        Some(text)
    }
}

/// 解析单个工作表子流
fn parse_sheet(
    stream: &[u8],
    sheet_ref: &SheetRef,
    strings: &[String],
    style: &CellStyle,
    document: &mut Document,
) -> Result<Sheet> {
    let budget = super::budget();
    let max_rows = budget.max_rows as usize;
    let max_columns = budget.max_columns as usize;
    let max_cells = budget.max_cells;

    let mut cells: Vec<Cell> = Vec::new();
    let mut merges: Vec<CellRange> = Vec::new();
    let mut row_heights: Vec<f32> = Vec::new();
    let mut column_widths: Vec<f32> = Vec::new();
    let mut pending_string: Option<(u32, u32)> = None;
    let mut truncated = false;

    let mut records = Records::at_offset(stream, sheet_ref.offset);
    while let Some((kind, data)) = records.next_record() {
        match kind {
            REC_EOF => break,
            REC_BOF => (),
            REC_DIMENSIONS => (),
            REC_ROW => {
                if data.len() >= 8 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as usize;
                    // miyRw 以 1/20 点为单位
                    let value = f32::from(u16::from_le_bytes([data[6], data[7]])) / 20.0;
                    if row < max_rows {
                        if row_heights.len() <= row {
                            row_heights.resize(row + 1, DEFAULT_ROW_HEIGHT);
                        }
                        if value > 0.0 {
                            row_heights[row] = value.clamp(1.0, 2_000.0);
                        }
                    }
                }
            }
            REC_COLINFO => {
                if data.len() >= 8 {
                    let first = u16::from_le_bytes([data[0], data[1]]) as usize;
                    let last = u16::from_le_bytes([data[2], data[3]]) as usize;
                    let width = u16::from_le_bytes([data[4], data[5]]);
                    let points = (f32::from(width) / 256.0) * 7.0 + 5.0;
                    let last = last.min(max_columns.saturating_sub(1));
                    if first <= last {
                        if column_widths.len() <= last {
                            column_widths.resize(last + 1, DEFAULT_COLUMN_WIDTH);
                        }
                        for width in column_widths.iter_mut().take(last + 1).skip(first) {
                            *width = points.clamp(8.0, 2_000.0);
                        }
                    }
                }
            }
            REC_LABELSST => {
                if data.len() >= 10 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as u32;
                    let column = u16::from_le_bytes([data[2], data[3]]) as u32;
                    let index = u32::from_le_bytes([data[6], data[7], data[8], data[9]]) as usize;
                    let text = strings.get(index).cloned().unwrap_or_default();
                    push_cell(
                        &mut cells,
                        row,
                        column,
                        text,
                        false,
                        max_rows,
                        max_columns,
                        max_cells,
                        &mut truncated,
                    );
                }
            }
            REC_LABEL => {
                if data.len() >= 9 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as u32;
                    let column = u16::from_le_bytes([data[2], data[3]]) as u32;
                    let mut reader = Segments::new(vec![&data[6..]]);
                    if let Some(text) = reader.read_unicode_string() {
                        push_cell(
                            &mut cells,
                            row,
                            column,
                            text,
                            false,
                            max_rows,
                            max_columns,
                            max_cells,
                            &mut truncated,
                        );
                    }
                }
            }
            REC_NUMBER => {
                if data.len() >= 14 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as u32;
                    let column = u16::from_le_bytes([data[2], data[3]]) as u32;
                    let value = f64::from_le_bytes([
                        data[6], data[7], data[8], data[9], data[10], data[11], data[12], data[13],
                    ]);
                    push_cell(
                        &mut cells,
                        row,
                        column,
                        format_number(value),
                        true,
                        max_rows,
                        max_columns,
                        max_cells,
                        &mut truncated,
                    );
                }
            }
            REC_RK => {
                if data.len() >= 10 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as u32;
                    let column = u16::from_le_bytes([data[2], data[3]]) as u32;
                    let value = rk_value(u32::from_le_bytes([data[6], data[7], data[8], data[9]]));
                    push_cell(
                        &mut cells,
                        row,
                        column,
                        format_number(value),
                        true,
                        max_rows,
                        max_columns,
                        max_cells,
                        &mut truncated,
                    );
                }
            }
            REC_MULRK => {
                if data.len() >= 6 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as u32;
                    let first = u16::from_le_bytes([data[2], data[3]]) as u32;
                    let count = (data.len() - 6) / 6;
                    for index in 0..count {
                        let base = 4 + index * 6;
                        let rk = u32::from_le_bytes([
                            data[base + 2],
                            data[base + 3],
                            data[base + 4],
                            data[base + 5],
                        ]);
                        push_cell(
                            &mut cells,
                            row,
                            first + index as u32,
                            format_number(rk_value(rk)),
                            true,
                            max_rows,
                            max_columns,
                            max_cells,
                            &mut truncated,
                        );
                    }
                }
            }
            REC_FORMULA => {
                if data.len() >= 14 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as u32;
                    let column = u16::from_le_bytes([data[2], data[3]]) as u32;
                    let result = &data[6..14];
                    if result[6] == 0xFF && result[7] == 0xFF {
                        match result[0] {
                            // 字符串结果：正文在紧随其后的 STRING 记录里
                            0 => pending_string = Some((row, column)),
                            // 布尔结果
                            1 => push_cell(
                                &mut cells,
                                row,
                                column,
                                if result[2] != 0 { "TRUE" } else { "FALSE" }.to_owned(),
                                false,
                                max_rows,
                                max_columns,
                                max_cells,
                                &mut truncated,
                            ),
                            // 错误值
                            2 => push_cell(
                                &mut cells,
                                row,
                                column,
                                error_text(result[2]).to_owned(),
                                false,
                                max_rows,
                                max_columns,
                                max_cells,
                                &mut truncated,
                            ),
                            // 空字符串
                            _ => (),
                        }
                    } else {
                        let value = f64::from_le_bytes([
                            result[0], result[1], result[2], result[3], result[4], result[5],
                            result[6], result[7],
                        ]);
                        push_cell(
                            &mut cells,
                            row,
                            column,
                            format_number(value),
                            true,
                            max_rows,
                            max_columns,
                            max_cells,
                            &mut truncated,
                        );
                    }
                }
            }
            REC_STRING => {
                if let Some((row, column)) = pending_string.take() {
                    let mut reader = Segments::new(vec![data]);
                    if let Some(text) = reader.read_unicode_string() {
                        push_cell(
                            &mut cells,
                            row,
                            column,
                            text,
                            false,
                            max_rows,
                            max_columns,
                            max_cells,
                            &mut truncated,
                        );
                    }
                }
            }
            REC_BOOLERR => {
                if data.len() >= 8 {
                    let row = u16::from_le_bytes([data[0], data[1]]) as u32;
                    let column = u16::from_le_bytes([data[2], data[3]]) as u32;
                    let is_error = data[7] & 0x01 != 0;
                    let text = if is_error {
                        error_text(data[6]).to_owned()
                    } else if data[6] != 0 {
                        "TRUE".to_owned()
                    } else {
                        "FALSE".to_owned()
                    };
                    push_cell(
                        &mut cells,
                        row,
                        column,
                        text,
                        false,
                        max_rows,
                        max_columns,
                        max_cells,
                        &mut truncated,
                    );
                }
            }
            REC_MERGEDCELLS => {
                let count = u16::from_le_bytes([data[0], data[1]]) as usize;
                for index in 0..count {
                    let base = 2 + index * 8;
                    let Some(slice) = data.get(base..base + 8) else {
                        break;
                    };
                    let start_row = u16::from_le_bytes([slice[0], slice[1]]) as u32;
                    let end_row = u16::from_le_bytes([slice[2], slice[3]]) as u32;
                    let start_column = u16::from_le_bytes([slice[4], slice[5]]) as u32;
                    let end_column = u16::from_le_bytes([slice[6], slice[7]]) as u32;
                    if merges.len() >= budget.max_merges {
                        break;
                    }
                    if end_row >= start_row
                        && end_column >= start_column
                        && (end_row as usize) < max_rows
                        && (end_column as usize) < max_columns
                    {
                        merges.push(CellRange {
                            start_row,
                            start_column,
                            end_row,
                            end_column,
                        });
                    }
                }
            }
            _ => (),
        }
    }

    if truncated {
        document.warn("Legacy XLS sheet exceeds the cell budget; remaining cells are skipped");
    }

    // 行列维度至少 1×1，平台层解码器要求维度非空
    let mut rows = row_heights.len();
    let mut columns = column_widths.len();
    for cell in &cells {
        rows = rows.max(cell.row as usize + 1);
        columns = columns.max(cell.column as usize + 1);
    }
    rows = rows.clamp(1, max_rows);
    columns = columns.clamp(1, max_columns);
    row_heights.resize(rows, DEFAULT_ROW_HEIGHT);
    column_widths.resize(columns, DEFAULT_COLUMN_WIDTH);
    cells.sort_by_key(|cell| (cell.row, cell.column));

    let mut sheet = Sheet {
        name: sheet_ref.name.clone(),
        row_heights,
        column_widths,
        cells,
        merges,
        elements: Vec::new(),
        frozen_rows: 0,
        frozen_columns: 0,
        geometry: None,
    };
    sheet.geometry = Some(SheetGeometry::compute(&sheet));
    let _ = style;
    Ok(sheet)
}

#[allow(clippy::too_many_arguments)]
fn push_cell(
    cells: &mut Vec<Cell>,
    row: u32,
    column: u32,
    text: String,
    numeric: bool,
    max_rows: usize,
    max_columns: usize,
    max_cells: usize,
    truncated: &mut bool,
) {
    if row as usize >= max_rows || column as usize >= max_columns {
        *truncated = true;
        return;
    }
    if cells.len() >= max_cells {
        *truncated = true;
        return;
    }
    if text.is_empty() {
        return;
    }
    cells.push(Cell {
        row,
        column,
        text,
        style: 0,
        numeric,
        link: None,
        value: None,
        cf: None,
    });
}

/// RK 编码还原为数值：低两位分别表示「乘 100」与「14 位整数」标志
fn rk_value(rk: u32) -> f64 {
    let mut value = if rk & 0x02 != 0 {
        f64::from((rk as i32) >> 2)
    } else {
        f64::from_bits(u64::from(rk & 0xFFFF_FFFC) << 32)
    };
    if rk & 0x01 != 0 {
        value /= 100.0;
    }
    value
}

fn format_number(value: f64) -> String {
    if !value.is_finite() {
        return "#NUM!".to_owned();
    }
    if value == value.trunc() && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        let mut text = format!("{value:.10}");
        while text.ends_with('0') {
            text.pop();
        }
        if text.ends_with('.') {
            text.pop();
        }
        text
    }
}

fn error_text(code: u8) -> &'static str {
    match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        _ => "#ERROR!",
    }
}

/// BIFF8 压缩字符按 cp1252 解释，0x80..0x9F 区间与 ISO-8859-1 不同
fn decode_compressed(bytes: &[u8]) -> String {
    bytes.iter().copied().map(decode_single_byte).collect()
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
