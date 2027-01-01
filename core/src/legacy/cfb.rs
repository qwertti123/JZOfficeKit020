//! OLE2 复合文件（Compound File Binary）容器读取。
//!
//! 旧版 `.doc` / `.xls` / `.ppt` 都是 OLE2 复合文件：内部是一条 FAT 链管理的「流」，
//! 流按名字索引（`WordDocument`、`Workbook`、`PowerPoint Document` 等）。本模块只实现
//! 读取所需的最小集合：头解析、FAT / DIFAT / MiniFAT 链、目录项，以及按名字取流。
//!
//! 所有长度都经过上限校验并检测环链，恶意的 FAT 表无法让读取陷入死循环或无限扩容。

use crate::{limits, Error, Result};

const MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FREE_SECTOR: u32 = 0xFFFF_FFFF;
const FAT_SECTOR: u32 = 0xFFFF_FFFD;
const DIFAT_SECTOR: u32 = 0xFFFF_FFFC;
const HEADER_BYTES: usize = 512;
/// 单个容器最多允许的扇区数，避免伪造的巨大 FAT 表占满内存
const MAX_SECTORS: usize = 4 * 1024 * 1024;
/// 目录项数量上限
const MAX_ENTRIES: usize = 65_536;

/// 是否为 OLE2 复合文件
#[must_use]
pub(crate) fn is_compound(bytes: &[u8]) -> bool {
    bytes.len() >= MAGIC.len() && bytes[..MAGIC.len()] == MAGIC
}

/// 目录项（只保留读取流所需的字段）
pub(crate) struct Entry {
    pub name: String,
    /// 0 未知、1 存储目录、2 流、5 根
    pub kind: u8,
    pub start: u32,
    pub size: u64,
}

/// 复合文件容器
pub(crate) struct Compound {
    data: Vec<u8>,
    sector_size: usize,
    mini_sector_size: usize,
    fat: Vec<u32>,
    mini_fat: Vec<u32>,
    entries: Vec<Entry>,
    mini_stream: Vec<u8>,
}

impl Compound {
    pub(crate) fn new(data: Vec<u8>) -> Result<Self> {
        if data.len() < HEADER_BYTES || !is_compound(&data) {
            return Err(Error::Invalid(
                "Legacy Office file is not a compound document",
            ));
        }
        let sector_shift = u16::from_le_bytes([data[0x1E], data[0x1F]]);
        let mini_shift = u16::from_le_bytes([data[0x20], data[0x21]]);
        if !(9..=12).contains(&sector_shift) || mini_shift != 6 {
            return Err(Error::Invalid("Invalid compound document sector size"));
        }
        let sector_size = 1_usize << sector_shift;
        let mini_sector_size = 1_usize << mini_shift;
        let fat_count = read_u32(&data, 0x2C)? as usize;
        let first_dir = read_u32(&data, 0x30)?;
        let first_mini_fat = read_u32(&data, 0x3C)?;
        let mini_fat_count = read_u32(&data, 0x40)? as usize;
        let first_difat = read_u32(&data, 0x44)?;
        let difat_count = read_u32(&data, 0x48)? as usize;

        let sector_count = data.len().saturating_sub(sector_size) / sector_size + 1;
        if sector_count > MAX_SECTORS {
            return Err(Error::Limit("Compound document has too many sectors"));
        }

        let mut compound = Self {
            data,
            sector_size,
            mini_sector_size,
            fat: Vec::new(),
            mini_fat: Vec::new(),
            entries: Vec::new(),
            mini_stream: Vec::new(),
        };

        compound.fat = compound.read_fat(fat_count, first_difat, difat_count)?;
        compound.mini_fat = compound.read_mini_fat(first_mini_fat, mini_fat_count)?;
        compound.entries = compound.read_directory(first_dir)?;
        let root = compound
            .entries
            .first()
            .ok_or(Error::Invalid("Compound document has no root entry"))?;
        if root.kind == 5 && root.size > 0 {
            compound.mini_stream = compound.read_chain(root.start, root.size, false)?;
        }
        Ok(compound)
    }

    /// 按名字查找流（大小写不敏感，取第一个匹配）
    pub(crate) fn stream(&self, name: &str) -> Result<Vec<u8>> {
        let entry = self
            .entries
            .iter()
            .find(|e| e.kind == 2 && e.name.eq_ignore_ascii_case(name))
            .ok_or_else(|| Error::MissingPart(name.to_owned()))?;
        self.read_chain(entry.start, entry.size, true)
    }

    /// 是否存在指定名字的流
    pub(crate) fn has_stream(&self, name: &str) -> bool {
        self.entries
            .iter()
            .any(|e| e.kind == 2 && e.name.eq_ignore_ascii_case(name))
    }

    fn read_fat(&self, fat_count: usize, first_difat: u32, difat_count: usize) -> Result<Vec<u32>> {
        let per_sector = self.sector_size / 4;
        let mut sectors: Vec<u32> = Vec::with_capacity(fat_count.min(4096));
        for index in 0..109 {
            let value = read_u32(&self.data, 0x4C + index * 4)?;
            if value != FREE_SECTOR && sectors.len() < fat_count {
                sectors.push(value);
            }
        }
        let mut current = first_difat;
        let mut visited = 0_usize;
        while current != END_OF_CHAIN && sectors.len() < fat_count && visited <= difat_count {
            let offset = self.sector_offset(current)?;
            for index in 0..per_sector.saturating_sub(1) {
                let value = read_u32(&self.data, offset + index * 4)?;
                if value != FREE_SECTOR && sectors.len() < fat_count {
                    sectors.push(value);
                }
            }
            current = read_u32(&self.data, offset + (per_sector - 1) * 4)?;
            visited += 1;
        }
        if sectors.len() < fat_count {
            return Err(Error::Invalid("Truncated compound FAT"));
        }
        sectors.truncate(fat_count);
        let mut fat = Vec::with_capacity(fat_count * per_sector);
        for sector in sectors {
            if sector == DIFAT_SECTOR || sector == FAT_SECTOR {
                return Err(Error::Invalid("Invalid compound FAT sector"));
            }
            let offset = self.sector_offset(sector)?;
            for index in 0..per_sector {
                fat.push(read_u32(&self.data, offset + index * 4)?);
            }
        }
        Ok(fat)
    }

    fn read_mini_fat(&self, first: u32, count: usize) -> Result<Vec<u32>> {
        if first == END_OF_CHAIN || count == 0 {
            return Ok(Vec::new());
        }
        let bytes = self.read_chain(
            first,
            u64::try_from(count)
                .unwrap_or(u64::MAX)
                .saturating_mul(self.sector_size as u64),
            false,
        )?;
        let mut fat = Vec::with_capacity(bytes.len() / 4);
        for chunk in bytes.as_chunks::<4>().0 {
            fat.push(u32::from_le_bytes(*chunk));
        }
        Ok(fat)
    }

    fn read_directory(&self, first: u32) -> Result<Vec<Entry>> {
        let bytes = self.read_chain(first, 0, false)?;
        let mut entries = Vec::new();
        for chunk in bytes.as_chunks::<128>().0 {
            if entries.len() >= MAX_ENTRIES {
                return Err(Error::Limit("Compound document has too many entries"));
            }
            let name_len = u16::from_le_bytes([chunk[64], chunk[65]]) as usize;
            let kind = chunk[66];
            let start = u32::from_le_bytes([chunk[116], chunk[117], chunk[118], chunk[119]]);
            let size = u64::from_le_bytes([
                chunk[120], chunk[121], chunk[122], chunk[123], chunk[124], chunk[125], chunk[126],
                chunk[127],
            ]);
            let name = if kind == 0 || !(2..=64).contains(&name_len) {
                String::new()
            } else {
                let units: Vec<u16> = chunk[..name_len - 2]
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                    .collect();
                String::from_utf16(&units).unwrap_or_default()
            };
            entries.push(Entry {
                name,
                kind,
                start,
                size,
            });
        }
        if entries.is_empty() {
            return Err(Error::Invalid("Compound document has an empty directory"));
        }
        Ok(entries)
    }

    /// 读取一条扇区链。`size` 为 0 时读完整条链（用于 FAT / 目录这类长度未知的链）。
    fn read_chain(&self, start: u32, size: u64, allow_mini: bool) -> Result<Vec<u8>> {
        let budget = limits::current().max_part_bytes;
        let use_mini = allow_mini && size > 0 && size < 4096;
        let (table, unit, total) = if use_mini {
            (
                &self.mini_fat,
                self.mini_sector_size,
                self.mini_stream.len(),
            )
        } else {
            (&self.fat, self.sector_size, self.data.len())
        };
        let mut out = Vec::new();
        let cap = if size > 0 {
            usize::try_from(size)
                .unwrap_or(usize::MAX)
                .min(budget as usize)
        } else {
            total
        };
        let mut sector = start;
        let mut steps = 0_usize;
        let max_steps = total / unit.max(1) + 1;
        while sector != END_OF_CHAIN && sector != FREE_SECTOR {
            if steps > max_steps {
                return Err(Error::Invalid("Compound document sector chain loops"));
            }
            steps += 1;
            let offset = if use_mini {
                (sector as usize)
                    .checked_mul(unit)
                    .ok_or(Error::Limit("Compound mini sector offset overflows"))?
            } else {
                self.sector_offset(sector)?
            };
            let end = offset.saturating_add(unit).min(total);
            if offset >= end {
                break;
            }
            let slice = if use_mini {
                &self.mini_stream[offset..end]
            } else {
                &self.data[offset..end]
            };
            out.extend_from_slice(slice);
            if out.len() > cap.max(1) && size > 0 {
                break;
            }
            let Some(next) = table.get(sector as usize).copied() else {
                break;
            };
            if next == sector {
                return Err(Error::Invalid("Compound document sector chain loops"));
            }
            sector = next;
        }
        if size > 0 {
            let expected = usize::try_from(size).unwrap_or(usize::MAX);
            if out.len() > expected {
                out.truncate(expected);
            }
        }
        if out.len() as u64 > budget {
            return Err(Error::Limit("Compound stream exceeds the size limit"));
        }
        Ok(out)
    }

    fn sector_offset(&self, sector: u32) -> Result<usize> {
        let index = usize::try_from(sector).map_err(|_| Error::Invalid("Invalid sector index"))?;
        let offset = (index + 1)
            .checked_mul(self.sector_size)
            .ok_or(Error::Limit("Compound sector offset overflows"))?;
        if offset > self.data.len() {
            return Err(Error::Invalid("Compound sector is out of range"));
        }
        Ok(offset)
    }
}

fn read_u32(data: &[u8], offset: usize) -> Result<u32> {
    let slice = data
        .get(offset..offset + 4)
        .ok_or(Error::Invalid("Truncated compound document"))?;
    Ok(u32::from_le_bytes([slice[0], slice[1], slice[2], slice[3]]))
}
