mod appearance;
mod cells;
mod colors;
mod coordinates;
mod dates;
mod drawing;
mod format;
mod styles;
mod worksheet;

pub(crate) use format::display as format_value;

use crate::limits;
use crate::model::{Document, Kind};
use crate::xml::Node;
use crate::{Error, Package, Result};
use styles::Style;

const MAX_PATH_COMMANDS: usize = 100_000;

/// 工作表最大行号（0-based 上限由档案决定）
pub(crate) fn max_rows() -> u32 {
    limits::current().max_rows
}

/// 工作表最大列号
pub(crate) fn max_columns() -> u32 {
    limits::current().max_columns
}

/// 全工作簿工作表数量上限
pub(crate) fn max_sheets() -> usize {
    limits::current().max_sheets
}

#[derive(Default)]
struct Budget {
    cells: usize,
    text: usize,
    merges: usize,
    elements: usize,
    path_commands: usize,
}

impl Budget {
    fn text_bytes(&mut self, bytes: usize) -> Result<()> {
        self.text += bytes;
        if self.text > limits::current().max_text_bytes {
            return Err(Error::Limit("XLSX text exceeds the text budget"));
        }
        Ok(())
    }

    fn text(&mut self, value: &str) -> Result<()> {
        self.text_bytes(value.len())
    }

    fn elements(&mut self, count: usize) -> Result<()> {
        self.elements += count;
        if self.elements > limits::current().max_sheet_elements {
            return Err(Error::Limit("XLSX exceeds the drawing element budget"));
        }
        Ok(())
    }

    /// 自定义路径命令预算：防止多预设图形与 `custGeom` 堆叠造成光栅化放大攻击。
    fn path_commands(&mut self, count: usize) -> Result<()> {
        self.path_commands = self.path_commands.saturating_add(count);
        if self.path_commands > MAX_PATH_COMMANDS {
            return Err(Error::Limit("XLSX exceeds 100000 custom path commands"));
        }
        Ok(())
    }

    fn cell(&mut self) -> Result<()> {
        self.cells += 1;
        if self.cells > limits::current().max_cells {
            return Err(Error::Limit("XLSX exceeds the cell budget"));
        }
        Ok(())
    }
}

struct Workbook {
    styles: Vec<Style>,
    strings: Vec<String>,
    date1904: bool,
    theme: crate::pptx::colors::Theme,
    budget: Budget,
}

pub(crate) fn parse(package: &mut Package, part: &str, scope: crate::Scope) -> Result<Document> {
    let root = package.xml(part)?;
    let mut document = Document::new(Kind::XLSX);
    let sheet_nodes = root
        .child("sheets")
        .ok_or(Error::Invalid("Missing XLSX sheets"))?;
    // 首屏只解析首个可见表、其余仅保留名称，总表数超限不拦截封面。
    if scope == crate::Scope::Full && sheet_nodes.named("sheet").count() > max_sheets() {
        return Err(Error::Limit("XLSX exceeds the sheet budget"));
    }
    let theme = related_xml(package, part, "theme")?;
    let style_root = related_xml(package, part, "styles")?;
    let styles = styles::parse(style_root.as_ref(), theme.as_ref(), &mut document)?;
    document.cell_styles = styles.iter().map(|style| style.cell.clone()).collect();
    let chart_theme = crate::pptx::colors::Theme::from_node(theme.as_ref(), &mut document);
    let mut workbook = Workbook {
        styles,
        strings: Vec::new(),
        date1904: root
            .child("workbookPr")
            .map_or(Ok(false), |n| boolean(n.attr("date1904"), false))?,
        theme: chart_theme,
        budget: Budget::default(),
    };
    if let Some(strings) = related_xml(package, part, "sharedStrings")? {
        if strings.name != "sst" {
            return Err(Error::Invalid("Invalid shared strings part"));
        }
        for node in strings.named("si") {
            if workbook.strings.len() >= limits::current().max_shared_strings {
                return Err(Error::Limit("XLSX exceeds the shared string budget"));
            }
            let text = rich_text(node);
            workbook.budget.text(&text)?;
            workbook.strings.push(text);
        }
    }
    let relationships = package.relationships(part)?;
    let mut names = std::collections::HashSet::new();
    // 首屏范围只解析首个可见工作表，其余工作表保留名称以便页数与切表栏仍可展示
    let first_viewport = scope == crate::Scope::FirstViewport;
    let mut parsed_sheets = 0_usize;
    for sheet in sheet_nodes.named("sheet") {
        let name = sheet.attr("name");
        if name.is_empty() || !names.insert(name.to_owned()) {
            return Err(Error::Invalid("Missing or duplicate XLSX sheet name"));
        }
        workbook.budget.text(name)?;
        match sheet.attr("state") {
            "hidden" | "veryHidden" => {
                document.warn("Hidden worksheets are not displayed");
                continue;
            }
            "" | "visible" => (),
            _ => return Err(Error::Invalid("Invalid worksheet visibility")),
        }
        let target = relationships
            .get(sheet.attr("r:id"))
            .ok_or(Error::Invalid("Missing worksheet relationship"))?;
        if first_viewport && parsed_sheets > 0 {
            // 首屏之外的工作表只保留名称与一格占位维度：页数与切表栏仍完整，但不读取其行列数据。
            // 平台层解码器要求行列维度非空（完整解析同样至少有 1 行 1 列），占位值不参与任何绘制。
            document.sheets.push(crate::spreadsheet::Sheet {
                name: name.to_owned(),
                row_heights: vec![15.0],
                column_widths: vec![48.0],
                cells: Vec::new(),
                merges: Vec::new(),
                elements: Vec::new(),
                frozen_rows: 0,
                frozen_columns: 0,
                geometry: Some(crate::spreadsheet::SheetGeometry::compute(
                    &crate::spreadsheet::Sheet {
                        name: name.to_owned(),
                        row_heights: vec![15.0],
                        column_widths: vec![48.0],
                        cells: Vec::new(),
                        merges: Vec::new(),
                        elements: Vec::new(),
                        frozen_rows: 0,
                        frozen_columns: 0,
                        geometry: None,
                    },
                )),
            });
            continue;
        }
        let node = package.xml(target)?;
        if node.name != "worksheet" {
            document.warn("Non-worksheet sheets are not supported");
            continue;
        }
        let mut parsed =
            worksheet::parse(package, target, &node, name, &mut workbook, &mut document)?;
        parsed.geometry = Some(crate::spreadsheet::SheetGeometry::compute(&parsed));
        document.sheets.push(parsed);
        parsed_sheets += 1;
    }
    if document.sheets.is_empty() {
        return Err(Error::Invalid(
            "Workbook has no visible supported worksheets",
        ));
    }
    Ok(document)
}

fn related_xml(package: &mut Package, source: &str, kind: &str) -> Result<Option<Node>> {
    match package.related_by_type(source, kind)? {
        Some(part) => package.xml(&part).map(Some),
        None => Ok(None),
    }
}

fn boolean(value: &str, fallback: bool) -> Result<bool> {
    match value {
        "" => Ok(fallback),
        "1" | "true" => Ok(true),
        "0" | "false" => Ok(false),
        _ => Err(Error::Invalid("Invalid XLSX boolean")),
    }
}

fn unsigned(value: &str) -> Result<u32> {
    if value.is_empty() || !value.bytes().all(|b| b.is_ascii_digit()) {
        return Err(Error::Invalid("Invalid XLSX integer"));
    }
    value
        .parse()
        .map_err(|_| Error::Invalid("Invalid XLSX integer"))
}

fn dimension(value: &str, fallback: f32, maximum: f32) -> Result<f32> {
    if value.is_empty() {
        return Ok(fallback);
    }
    let value = value
        .parse::<f32>()
        .map_err(|_| Error::Invalid("Invalid XLSX dimension"))?;
    if !value.is_finite() || !(0.0..=maximum).contains(&value) {
        return Err(Error::Invalid("Invalid XLSX dimension"));
    }
    Ok(value)
}

fn rich_text(node: &Node) -> String {
    let mut result = String::new();
    for child in &node.children {
        match child.name.as_str() {
            "t" => result.push_str(&child.text),
            "r" => {
                for text in child.named("t") {
                    result.push_str(&text.text);
                }
            }
            _ => (),
        }
    }
    result
}
