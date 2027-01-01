//! 解析资源限额档案。
//!
//! 历史上解析器的各项上限（行数、列数、单元格数、正文块数、字数、包体积等）以常量写死在
//! 各模块内，Android 侧再按同一组数字做二次校验。本模块把这些上限集中成可切换的「档案」：
//!
//! - [`Profile::Standard`]：与历史版本完全一致的保守上限，适合旧版行为回归与低内存设备；
//! - [`Profile::Large`]（默认）：面向大文件，上限按 Office 格式实际能力设定，普通手机可承载
//!   数万行表格与数万段正文；
//! - [`Profile::Extreme`]：接近格式理论上限（Excel 1048576 行 × 16384 列、Word 数十万段），
//!   仅在明确知道设备内存充足时使用。
//!
//! 档案通过线程局部变量生效：解析是同步的，调用方用 [`with_profile`] 包住一次解析即可，
//! 不会影响同进程内其它线程正在进行的解析（例如两个预览页同时打开不同大小的文档）。

use std::cell::Cell;

/// 解析档案。数值越大，可打开的文档越大，峰值内存也越高。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum Profile {
    /// 历史保守上限，与旧版本二进制行为一致
    Standard,
    /// 大文件档案（默认）
    #[default]
    Large,
    /// 接近格式理论上限
    Extreme,
}

impl Profile {
    /// 跨语言协议使用的稳定标识（Android `OfficeLimits.Profile` 与之对应）
    #[must_use]
    pub const fn id(self) -> u8 {
        match self {
            Self::Standard => 0,
            Self::Large => 1,
            Self::Extreme => 2,
        }
    }

    /// 由跨语言协议标识还原档案，未知值回落到 [`Profile::Large`]
    #[must_use]
    pub const fn from_id(id: i32) -> Self {
        match id {
            0 => Self::Standard,
            2 => Self::Extreme,
            _ => Self::Large,
        }
    }

    /// 按名称解析档案（`standard` / `large` / `extreme`，大小写不敏感），未知名称返回 None
    #[must_use]
    pub fn from_name(name: &str) -> Option<Self> {
        match name.trim().to_ascii_lowercase().as_str() {
            "standard" | "small" | "default" => Some(Self::Standard),
            "large" | "big" => Some(Self::Large),
            "extreme" | "max" => Some(Self::Extreme),
            _ => None,
        }
    }
}

/// 单个档案下的全部资源上限。
#[derive(Debug, Clone, Copy)]
pub struct Limits {
    /// 输入文件字节上限
    pub max_input_bytes: u64,
    /// 整包累计解压字节上限
    pub max_expanded_bytes: u64,
    /// 单次读取单个 XML 部件时的字节上限
    pub max_part_bytes: u64,
    /// 单个 XML 部件允许的节点数上限，超出后拒绝解析该部件
    pub max_xml_nodes: usize,
    /// 工作表数量上限
    pub max_sheets: usize,
    /// 工作表最大行号上限（Excel 格式上限为 1048576）
    pub max_rows: u32,
    /// 工作表最大列号上限（Excel 格式上限为 16384）
    pub max_columns: u32,
    /// 全工作簿保留的单元格数量上限
    pub max_cells: usize,
    /// 共享字符串条目上限
    pub max_shared_strings: usize,
    /// 单个工作表合并区域数量上限
    pub max_merges: usize,
    /// 全文档累计文本字节上限
    pub max_text_bytes: usize,
    /// DOCX 正文块数量上限
    pub max_docx_blocks: usize,
    /// DOCX 单个页眉/页脚部件的块数量上限
    pub max_section_blocks: usize,
    /// DOCX 表格行数上限
    pub max_table_rows: usize,
    /// DOCX / PPTX 表格列数上限
    pub max_table_columns: usize,
    /// DOCX 表格单元格数量上限
    pub max_table_cells: usize,
    /// PPTX 幻灯片数量上限
    pub max_slides: usize,
    /// 大纲目录条目上限
    pub max_outline_items: usize,
    /// 单次全文检索返回的命中条数上限
    pub max_search_matches: usize,
    /// 单元格预览文本保留的 UTF-16 码元上限
    pub max_cell_preview_utf16: usize,
    /// 工作簿浮动元素（图表等）数量上限
    pub max_sheet_elements: usize,
    /// 单个 XLSX 样式表（fonts/fills/borders/cellXfs 等）的条目上限
    pub max_cell_styles: usize,
    /// 单次提交的段落文字编辑条数上限
    pub max_text_edits: usize,
    /// 正文块数量达到上限时是否截断后续内容（true）还是直接报错（false）
    pub truncate_docx_blocks: bool,
}

impl Limits {
    /// 历史保守上限
    pub const STANDARD: Self = Self {
        max_input_bytes: 128 * 1024 * 1024,
        max_expanded_bytes: 256 * 1024 * 1024,
        max_part_bytes: 4 * 1024 * 1024,
        max_xml_nodes: 60_000,
        max_sheets: 32,
        max_rows: 10_000,
        max_columns: 256,
        max_cells: 50_000,
        max_shared_strings: 50_000,
        max_merges: 1_000,
        max_text_bytes: 8 * 1024 * 1024,
        max_docx_blocks: 5_000,
        max_section_blocks: 500,
        max_table_rows: 500,
        max_table_columns: 32,
        max_table_cells: 5_000,
        max_slides: 100,
        max_outline_items: 500,
        max_search_matches: 1_000,
        max_cell_preview_utf16: 4_096,
        max_sheet_elements: 5_000,
        max_cell_styles: 2_048,
        max_text_edits: 2_000,
        truncate_docx_blocks: false,
    };

    /// 大文件档案（默认）
    pub const LARGE: Self = Self {
        max_input_bytes: 1024 * 1024 * 1024,
        max_expanded_bytes: 2048 * 1024 * 1024,
        max_part_bytes: 256 * 1024 * 1024,
        max_xml_nodes: 2_000_000,
        max_sheets: 255,
        max_rows: 1_048_576,
        max_columns: 16_384,
        max_cells: 2_000_000,
        max_shared_strings: 2_000_000,
        max_merges: 100_000,
        max_text_bytes: 512 * 1024 * 1024,
        max_docx_blocks: 300_000,
        max_section_blocks: 20_000,
        max_table_rows: 100_000,
        max_table_columns: 256,
        max_table_cells: 2_000_000,
        max_slides: 2_000,
        max_outline_items: 20_000,
        max_search_matches: 100_000,
        max_cell_preview_utf16: 32_768,
        max_sheet_elements: 50_000,
        max_cell_styles: 8_192,
        max_text_edits: 20_000,
        truncate_docx_blocks: true,
    };

    /// 接近格式理论上限的档案
    pub const EXTREME: Self = Self {
        max_input_bytes: 2048 * 1024 * 1024,
        max_expanded_bytes: 8192 * 1024 * 1024,
        max_part_bytes: 1024 * 1024 * 1024,
        max_xml_nodes: 8_000_000,
        max_sheets: 1024,
        max_rows: 1_048_576,
        max_columns: 16_384,
        max_cells: 20_000_000,
        max_shared_strings: 10_000_000,
        max_merges: 1_000_000,
        max_text_bytes: 2048 * 1024 * 1024,
        max_docx_blocks: 2_000_000,
        max_section_blocks: 100_000,
        max_table_rows: 1_000_000,
        max_table_columns: 1024,
        max_table_cells: 10_000_000,
        max_slides: 10_000,
        max_outline_items: 100_000,
        max_search_matches: 1_000_000,
        max_cell_preview_utf16: 65_536,
        max_sheet_elements: 500_000,
        max_cell_styles: 32_768,
        max_text_edits: 100_000,
        truncate_docx_blocks: true,
    };

    /// 取指定档案对应的上限表
    #[must_use]
    pub const fn of(profile: Profile) -> &'static Self {
        match profile {
            Profile::Standard => &Self::STANDARD,
            Profile::Large => &Self::LARGE,
            Profile::Extreme => &Self::EXTREME,
        }
    }
}

thread_local! {
    static ACTIVE: Cell<Profile> = const { Cell::new(Profile::Large) };
}

/// 当前线程生效的档案
#[must_use]
pub fn current_profile() -> Profile {
    ACTIVE.with(Cell::get)
}

/// 当前线程生效的上限表
#[must_use]
pub fn current() -> &'static Limits {
    Limits::of(current_profile())
}

struct Restore(Profile);

impl Drop for Restore {
    fn drop(&mut self) {
        ACTIVE.with(|cell| cell.set(self.0));
    }
}

/// 在指定档案下执行一段解析逻辑，返回后自动恢复原有档案（panic 退出同样恢复）。
///
/// 档案是线程局部的，因此多个线程可以同时用不同档案解析不同文档而互不干扰。
pub fn with_profile<T>(profile: Profile, f: impl FnOnce() -> T) -> T {
    let previous = ACTIVE.with(|cell| cell.replace(profile));
    let _restore = Restore(previous);
    f()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn profile_round_trips_through_id() {
        for profile in [Profile::Standard, Profile::Large, Profile::Extreme] {
            assert_eq!(Profile::from_id(i32::from(profile.id())), profile);
        }
        assert_eq!(Profile::from_id(99), Profile::Large);
    }

    #[test]
    fn with_profile_restores_previous_value() {
        assert_eq!(current_profile(), Profile::Large);
        with_profile(Profile::Standard, || {
            assert_eq!(current_profile(), Profile::Standard);
            assert_eq!(current().max_docx_blocks, 5_000);
        });
        assert_eq!(current_profile(), Profile::Large);
    }

    #[test]
    fn large_profile_raises_every_structural_budget() {
        let standard = Limits::STANDARD;
        let large = Limits::LARGE;
        assert!(large.max_rows > standard.max_rows);
        assert!(large.max_columns > standard.max_columns);
        assert!(large.max_cells > standard.max_cells);
        assert!(large.max_docx_blocks > standard.max_docx_blocks);
        assert!(large.max_text_bytes > standard.max_text_bytes);
        assert!(large.max_sheets > standard.max_sheets);
        assert!(large.max_cell_styles > standard.max_cell_styles);
        assert!(large.max_slides > standard.max_slides);
        assert_eq!(large.max_rows, 1_048_576);
        assert_eq!(large.max_columns, 16_384);
        assert_eq!(Limits::EXTREME.max_rows, 1_048_576);
        assert_eq!(Limits::EXTREME.max_columns, 16_384);
    }
}
