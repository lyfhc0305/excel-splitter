//! Read and write xlsx packages.
//!
//! Cells keep their original style indexes. The output keeps the theme and the
//! shared strings and custom number formats in use, including rich text.
//! What changes is the sheet grid: kept rows or columns are renumbered and formulas,
//! merges, print settings, filters, names and comments follow them.

use crate::dates::{builtin_number_format, from_excel, is_date_format, parse_iso_date, ExcelValue};
use crate::error::{Error, Result};
use crate::formula::{bisect_left, bisect_right, translate_formula, Mapper};
use crate::refs::{column_index, column_letter, parse_cell};
use crate::xmlutil::{
    attr, ensure_xmlns_r, escape_text, find_tag_end, find_tag_start, local_name, map_element_text,
    open_and_inner, parse_start_tag, remove_attr, render_start_tag, set_attr, StartTag,
};
use roxmltree::Node;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::io::{Cursor, Read, Write};
use std::path::Path;

mod output_styles;

const NS_REL_SHEET: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const NS_REL_STYLES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const NS_REL_THEME: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
const NS_REL_SST: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
const NS_REL_HYPER: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const NS_REL_COMMENTS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const NS_REL_VML: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
const NS_PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_OFFICE_DOC: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const NS_CORE: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const NS_APP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";

type AttrList = Vec<(String, String)>;
type PlacedCells = BTreeMap<(u32, u32), (String, (u32, u32))>;
type HyperRels = Vec<(String, String)>;

#[derive(Clone, Debug)]
enum FormulaKind {
    Normal(String),
    Shared { si: u32, text: Option<String> },
    BrokenShared(String),
    Array,
}

#[derive(Clone, Debug)]
enum CellPayload {
    Empty,
    Bool(bool),
    Error(String),
    SharedString {
        index: usize,
        element: std::ops::Range<usize>,
    },
    InlineStr(String),
    Str(String),
    IsoDate(String),
    Number(String),
}

#[derive(Clone, Debug)]
struct Cell {
    open: String,
    inner: String,
    formula: Option<FormulaKind>,
    payload: CellPayload,
    style: Option<u32>,
}

#[derive(Clone, Debug)]
struct ColSpan {
    min: u32,
    max: u32,
    attrs: Vec<(String, String)>,
}

#[derive(Clone, Debug)]
struct FilterCol {
    col_id: u32,
    raw: String,
    values: Option<FilterValues>,
}

#[derive(Clone, Debug)]
struct FilterValues {
    // Spans are relative to the original filterColumn XML, including any prefixes.
    span: std::ops::Range<usize>,
    entries: Vec<(String, std::ops::Range<usize>)>,
    has_other_criteria: bool,
}

#[derive(Clone, Debug)]
struct AutoFilter {
    refer: String,
    columns: Vec<FilterCol>,
    sort_xml: Option<String>,
}

#[derive(Clone, Debug)]
struct CfBlock {
    sqref: String,
    rules: Vec<String>,
}

#[derive(Clone, Debug)]
struct Note {
    row: u32,
    col: u32,
    raw: String,
}

#[derive(Clone, Debug)]
struct Hyperlink {
    row: u32,
    col: u32,
    location: Option<String>,
    target: Option<String>,
    tooltip: Option<String>,
    display: Option<String>,
}

#[derive(Clone, Debug)]
struct PageBreaks {
    raw: String,
    items: Vec<(u32, Vec<(String, String)>)>,
    rows: bool,
}

#[derive(Clone, Debug)]
pub struct DefinedName {
    pub name: String,
    pub text: String,
    pub local_sheet: Option<u32>,
    pub hidden: bool,
}

#[derive(Clone, Debug)]
pub struct Sheet {
    pub name: String,
    pub state: String,
    index: u32,
    root_open: String,
    cells: HashMap<(u32, u32), Cell>,
    rows: BTreeMap<u32, String>,
    cols_raw: Option<String>,
    cols: Vec<ColSpan>,
    merges: Vec<(u32, u32, u32, u32)>,
    // Only the first cell contains <f>. The other cells can contain stale cached values.
    array_ranges: Vec<(u32, u32, u32, u32)>,
    merge_slave_anchor: HashMap<(u32, u32), (u32, u32)>,
    large_merges: Vec<(u32, u32, u32, u32)>,
    auto_filter: Option<AutoFilter>,
    conditionals: Vec<CfBlock>,
    validations: Vec<String>,
    hyperlinks: Vec<Hyperlink>,
    notes: Vec<Note>,
    authors: Vec<String>,
    comments_open: String,
    comment_list_open: String,
    vml: Option<String>,
    row_breaks: Option<PageBreaks>,
    col_breaks: Option<PageBreaks>,
    freeze: Option<(u32, u32)>,
    view_attrs: Vec<(String, String)>,
    sheet_pr: Option<String>,
    sheet_format: Option<String>,
    sheet_calc: Option<String>,
    protection: Option<String>,
    phonetic: Option<String>,
    print_options: Option<String>,
    page_margins: Option<String>,
    page_setup: Option<String>,
    header_footer: Option<String>,
    custom_properties: Option<String>,
    ignored_errors: Option<String>,
    ext_lst: Option<String>,
    has_drawing: bool,
    pub unsupported: Vec<String>,
    pub max_row: u32,
    pub max_col: u32,
}

#[derive(Clone, Debug)]
struct WorkbookBits {
    root_open: String,
    file_version: Option<String>,
    workbook_pr: Option<String>,
    protection: Option<String>,
    file_sharing: Option<String>,
    ext_lst: Option<String>,
    calc_id: Option<String>,
}

#[derive(Clone, Debug)]
pub struct Book {
    pub epoch_1904: bool,
    pub sheets: Vec<Sheet>,
    pub defined_names: Vec<DefinedName>,
    styles_xml: Vec<u8>,
    shared_strings: Option<SharedStrings>,
    theme: Option<(String, Vec<u8>)>,
    core_xml: Option<Vec<u8>>,
    xf_num_fmt: Vec<u32>,
    custom_formats: HashMap<u32, String>,
    bits: WorkbookBits,
    pub vba: bool,
}

impl Book {
    pub fn sheet(&self, name: Option<&str>) -> Result<&Sheet> {
        if self.sheets.is_empty() {
            return Err(Error::msg("文件中没有可拆分的数据工作表。"));
        }
        if let Some(name) = name {
            self.sheets
                .iter()
                .find(|sheet| sheet.name == name)
                .ok_or_else(|| Error::msg(format!("找不到工作表：{name}")))
        } else {
            Ok(&self.sheets[0])
        }
    }

    pub fn sheet_names(&self) -> Vec<String> {
        self.sheets.iter().map(|sheet| sheet.name.clone()).collect()
    }

    pub fn cell_value(&self, sheet: &Sheet, row: u32, col: u32) -> ExcelValue {
        let (row, col) = sheet.resolve_merge(row, col);
        self.raw_cell_value(sheet, row, col)
    }

    pub fn raw_cell_value(&self, sheet: &Sheet, row: u32, col: u32) -> ExcelValue {
        let Some(cell) = sheet.cells.get(&(row, col)) else {
            return ExcelValue::Empty;
        };
        if let Some(formula) = &cell.formula {
            let text = match formula {
                FormulaKind::Normal(text)
                | FormulaKind::Shared {
                    text: Some(text), ..
                }
                | FormulaKind::BrokenShared(text) => text.clone(),
                FormulaKind::Shared { text: None, .. } | FormulaKind::Array => String::new(),
            };
            let shown = if text.starts_with('=') {
                text
            } else {
                format!("={text}")
            };
            return ExcelValue::Formula(shown);
        }
        self.payload_value(cell)
    }

    fn payload_value(&self, cell: &Cell) -> ExcelValue {
        match &cell.payload {
            CellPayload::Empty => ExcelValue::Empty,
            CellPayload::Bool(value) => ExcelValue::Bool(*value),
            CellPayload::Error(err) => ExcelValue::Error(err.clone()),
            CellPayload::SharedString { index, .. } => self
                .shared_strings
                .as_ref()
                .and_then(|table| table.items.get(*index))
                .map(|item| ExcelValue::Text(item.text.clone()))
                .unwrap_or(ExcelValue::Empty),
            CellPayload::InlineStr(text) | CellPayload::Str(text) => {
                if text.is_empty() {
                    ExcelValue::Empty
                } else {
                    ExcelValue::Text(text.clone())
                }
            }
            CellPayload::IsoDate(raw) => {
                parse_iso_date(raw).unwrap_or_else(|| ExcelValue::Text(raw.clone()))
            }
            CellPayload::Number(raw) => self.number_value(raw, cell.style),
        }
    }

    fn number_value(&self, raw: &str, style: Option<u32>) -> ExcelValue {
        let Ok(number) = raw.trim().parse::<f64>() else {
            return ExcelValue::Text(raw.to_string());
        };
        let format = self.number_format(style);
        if is_date_format(&format) {
            from_excel(number, self.epoch_1904)
        } else {
            ExcelValue::Number(number)
        }
    }

    fn number_format(&self, style: Option<u32>) -> String {
        let index = style.unwrap_or(0) as usize;
        let id = self.xf_num_fmt.get(index).copied().unwrap_or(0);
        self.custom_formats
            .get(&id)
            .cloned()
            .or_else(|| builtin_number_format(id).map(str::to_string))
            .unwrap_or_else(|| "General".to_string())
    }

    pub fn feature_error(&self, sheet: &Sheet) -> Result<()> {
        let mut labels = Vec::new();
        if self.vba {
            labels.push("VBA 宏".to_string());
        }
        for label in ["图表", "图片", "数据透视表", "Excel 表对象"] {
            if sheet.unsupported.iter().any(|item| item == label) {
                labels.push(label.to_string());
            }
        }
        for extra in &sheet.unsupported {
            if !labels.iter().any(|item| item == extra) {
                labels.push(extra.clone());
            }
        }
        if labels.is_empty() {
            Ok(())
        } else {
            Err(Error::msg(format!(
                "此工作表含有尚不能完整保留的内容：{}。请先在副本中处理这些内容后拆分。",
                labels.join("、")
            )))
        }
    }
}

impl Sheet {
    pub(crate) fn check_array_keys(
        &self,
        start: u32,
        end: u32,
        key: u32,
        by_columns: bool,
    ) -> Result<()> {
        for &(r1, c1, r2, c2) in &self.array_ranges {
            let overlaps = if by_columns {
                (r1..=r2).contains(&key) && c1 <= end && c2 >= start
            } else {
                (c1..=c2).contains(&key) && r1 <= end && r2 >= start
            };
            if overlaps {
                return Err(Error::msg(
                    "分组关键单元格在数组公式或数据表公式范围内，请先转换为值。",
                ));
            }
        }
        Ok(())
    }

    pub fn merges(&self) -> &[(u32, u32, u32, u32)] {
        &self.merges
    }

    pub fn cell_style(&self, row: u32, col: u32) -> Option<u32> {
        self.cells.get(&(row, col)).and_then(|cell| cell.style)
    }

    pub fn resolve_merge(&self, row: u32, col: u32) -> (u32, u32) {
        if let Some(&anchor) = self.merge_slave_anchor.get(&(row, col)) {
            return anchor;
        }
        for (r1, c1, r2, c2) in &self.large_merges {
            if *r1 <= row && row <= *r2 && *c1 <= col && col <= *c2 {
                return (*r1, *c1);
            }
        }
        (row, col)
    }

    pub(crate) fn is_merge_slave(&self, row: u32, col: u32) -> bool {
        if self.merge_slave_anchor.contains_key(&(row, col)) {
            return true;
        }
        self.large_merges.iter().any(|(r1, c1, r2, c2)| {
            *r1 <= row && row <= *r2 && *c1 <= col && col <= *c2 && !(*r1 == row && *c1 == col)
        })
    }
}

pub fn load_path(path: &Path) -> Result<Book> {
    if !path.is_file() {
        return Err(Error::msg(format!("找不到输入文件：{}", path.display())));
    }
    let bytes = std::fs::read(path)?;
    load_bytes(&bytes)
}

pub fn load_bytes(bytes: &[u8]) -> Result<Book> {
    let parts = unzip(bytes)?;
    let pkg_rels = rels_of_package(&parts);
    if pkg_rels
        .iter()
        .any(|rel| rel.kind.contains("purl.oclc.org/ooxml"))
    {
        return Err(Error::msg(
            "暂不支持 Strict OOXML 格式，请先在 Excel 中另存为普通 .xlsx 后重试。",
        ));
    }
    let vba = parts
        .keys()
        .any(|name| name.replace('\\', "/").ends_with("vbaProject.bin"));
    let workbook_path = find_workbook(&parts)?;
    let workbook_xml = to_text(
        parts
            .get(&workbook_path)
            .ok_or_else(|| Error::msg("xlsx 中没有 workbook.xml"))?,
    )?;
    let rels_path = rels_for(&workbook_path);
    let rels_xml = parts
        .get(&rels_path)
        .map(|bytes| to_text(bytes))
        .transpose()?
        .unwrap_or_default();
    let rels = parse_rels(&rels_xml);
    let doc = roxmltree::Document::parse(&workbook_xml)?;
    let root = doc.root_element();
    if root
        .tag_name()
        .namespace()
        .is_some_and(|ns| ns.contains("purl.oclc.org/ooxml"))
    {
        return Err(Error::msg(
            "暂不支持 Strict OOXML 格式，请先在 Excel 中另存为普通 .xlsx 后重试。",
        ));
    }
    let root_open = {
        let (open, _) = open_and_inner(node_slice(&workbook_xml, root));
        if open.is_empty() {
            "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">".to_string()
        } else {
            open
        }
    };
    let mut bits = WorkbookBits {
        root_open,
        file_version: None,
        workbook_pr: None,
        protection: None,
        file_sharing: None,
        ext_lst: None,
        calc_id: None,
    };
    let mut epoch_1904 = false;
    let mut defined_names = Vec::new();
    let mut sheet_refs = Vec::new();
    for child in root.children().filter(|node| node.is_element()) {
        let xml = node_slice(&workbook_xml, child).to_string();
        match child.tag_name().name() {
            "fileVersion" => bits.file_version = Some(xml),
            "workbookPr" => {
                epoch_1904 = matches!(child.attribute("date1904"), Some("1") | Some("true"));
                bits.workbook_pr = Some(xml);
            }
            "workbookProtection" => bits.protection = Some(xml),
            "fileSharing" => bits.file_sharing = Some(xml),
            "calcPr" => bits.calc_id = child.attribute("calcId").map(str::to_string),
            "extLst" => bits.ext_lst = Some(xml),
            "definedNames" => defined_names = parse_defined_names(child),
            "sheets" => {
                for sheet in child.children().filter(|node| node.is_element()) {
                    let name = sheet.attribute("name").unwrap_or("Sheet").to_string();
                    let state = sheet.attribute("state").unwrap_or("visible").to_string();
                    let rid = sheet
                        .attributes()
                        .find(|item| item.name() == "id")
                        .map(|item| item.value().to_string())
                        .unwrap_or_default();
                    sheet_refs.push((name, state, rid));
                }
            }
            _ => {}
        }
    }
    let styles_target = rel_target(&rels, NS_REL_STYLES);
    let styles_path = styles_target
        .as_deref()
        .map(|target| resolve_target(&workbook_path, target))
        .unwrap_or_else(|| "xl/styles.xml".to_string());
    let styles_xml = parts
        .get(&styles_path)
        .cloned()
        .unwrap_or_else(|| minimal_styles().into_bytes());
    let (xf_num_fmt, custom_formats) = parse_style_formats(&to_text(&styles_xml)?);
    let sst_target = rel_target(&rels, NS_REL_SST);
    let shared_strings = sst_target
        .as_deref()
        .map(|target| resolve_target(&workbook_path, target))
        .and_then(|path| parts.get(&path))
        .map(|bytes| parse_shared_strings(&to_text(bytes)?))
        .transpose()?;
    let theme = rel_target(&rels, NS_REL_THEME).and_then(|target| {
        let path = resolve_target(&workbook_path, &target);
        parts.get(&path).map(|bytes| (path, bytes.clone()))
    });
    let core_xml = rels_of_package(&parts)
        .into_iter()
        .find(|rel| rel.kind == NS_CORE)
        .and_then(|rel| parts.get(rel.target.trim_start_matches('/')).cloned());
    let mut sheets = Vec::new();
    for (index, (name, state, rid)) in sheet_refs.into_iter().enumerate() {
        let Some(rel) = rels.iter().find(|rel| rel.id == rid) else {
            continue;
        };
        if rel.kind != NS_REL_SHEET && !rel.kind.ends_with("/worksheet") {
            continue;
        }
        let path = resolve_target(&workbook_path, &rel.target);
        let Some(bytes) = parts.get(&path) else {
            continue;
        };
        let xml = to_text(bytes)?;
        let mut sheet = parse_sheet(&xml, name, state, index as u32)?;
        let sheet_rels = parse_rels(
            &parts
                .get(&rels_for(&path))
                .map(|bytes| to_text(bytes).unwrap_or_default())
                .unwrap_or_default(),
        );
        attach_sheet_parts(&mut sheet, &path, &sheet_rels, &parts);
        sheets.push(sheet);
    }
    Ok(Book {
        epoch_1904,
        sheets,
        defined_names,
        styles_xml,
        shared_strings,
        theme,
        core_xml,
        xf_num_fmt,
        custom_formats,
        bits,
        vba,
    })
}

struct BuiltSheet {
    title: String,
    xml: String,
    names: Vec<DefinedName>,
    ref_cells: Vec<String>,
    comments_xml: Option<String>,
    vml_xml: Option<String>,
    hyper_rels: Vec<(String, String)>,
}

type AxisCell<'a> = ((u32, u32), &'a Cell);
pub type GroupProgress<'a> = dyn FnMut(u32, u32, &str) -> Result<()> + 'a;

pub struct SheetIndex<'a> {
    by_axis: HashMap<u32, Vec<AxisCell<'a>>>,
}

pub fn index_sheet(sheet: &Sheet, by_columns: bool) -> SheetIndex<'_> {
    let mut by_axis: HashMap<u32, Vec<AxisCell<'_>>> = HashMap::new();
    for (&(row, col), cell) in &sheet.cells {
        let axis = if by_columns { col } else { row };
        by_axis.entry(axis).or_default().push(((row, col), cell));
    }
    SheetIndex { by_axis }
}

pub fn build_one_file(
    book: &Book,
    sheet: &Sheet,
    indexes: &[u32],
    leading: u32,
    trailing: u32,
    by_columns: bool,
    label: &str,
) -> Result<(Vec<u8>, Vec<String>)> {
    let index = index_sheet(sheet, by_columns);
    build_one_file_with_index(
        book, sheet, &index, indexes, leading, trailing, by_columns, label,
    )
}

#[allow(clippy::too_many_arguments)]
pub fn build_one_file_with_index(
    book: &Book,
    sheet: &Sheet,
    index: &SheetIndex<'_>,
    indexes: &[u32],
    leading: u32,
    trailing: u32,
    by_columns: bool,
    label: &str,
) -> Result<(Vec<u8>, Vec<String>)> {
    let included = crate::group::included_indices(
        if by_columns {
            sheet.max_col
        } else {
            sheet.max_row
        },
        indexes,
        leading,
        trailing,
    );
    let mut strings = OutputStrings::default();
    let built = build_one(
        book,
        sheet,
        index,
        &included,
        by_columns,
        &sheet.name,
        false,
        true,
        &mut strings,
    )?;
    let warnings = warning_lines(&built.ref_cells, &built.title, false, label);
    let bytes = package(book, &[built], &strings)?;
    Ok((bytes, warnings))
}

#[allow(clippy::too_many_arguments)]
pub fn build_combined_file(
    book: &Book,
    sheet: &Sheet,
    groups: &[(String, Vec<u32>)],
    leading: u32,
    trailing: u32,
    by_columns: bool,
    file_name: &str,
    mut on_group: Option<&mut GroupProgress<'_>>,
) -> Result<(Vec<u8>, Vec<String>, Vec<String>)> {
    let sheet_index = index_sheet(sheet, by_columns);
    let titles = crate::names::plan_sheet_titles(
        &groups
            .iter()
            .map(|(name, _)| name.clone())
            .collect::<Vec<_>>(),
    );
    let total = groups.len() as u32;
    let mut built = Vec::new();
    let mut strings = OutputStrings::default();
    for (index, ((group_name, indexes), title)) in groups.iter().zip(titles.iter()).enumerate() {
        if let Some(callback) = on_group.as_mut() {
            callback(index as u32, total, group_name)?;
        }
        let included = crate::group::included_indices(
            if by_columns {
                sheet.max_col
            } else {
                sheet.max_row
            },
            indexes,
            leading,
            trailing,
        );
        built.push(build_one(
            book,
            sheet,
            &sheet_index,
            &included,
            by_columns,
            title,
            true,
            index == 0,
            &mut strings,
        )?);
    }
    let mut warnings = Vec::new();
    for item in &built {
        warnings.extend(warning_lines(&item.ref_cells, &item.title, true, file_name));
    }
    let bytes = package(book, &built, &strings)?;
    Ok((bytes, warnings, titles))
}

fn warning_lines(
    cells: &[String],
    sheet_title: &str,
    single: bool,
    file_name: &str,
) -> Vec<String> {
    if cells.is_empty() {
        return Vec::new();
    }
    let shown = cells.iter().take(5).cloned().collect::<Vec<_>>().join("、");
    let label = if single {
        format!("{file_name} 的“{sheet_title}”工作表")
    } else {
        file_name.to_string()
    };
    vec![format!(
        "{label}：{} 个单元格含 #REF!（如 {shown}），请核对被剔除数据的引用。",
        cells.len()
    )]
}

pub fn warnings_for(
    cells: &[String],
    sheet_title: &str,
    single: bool,
    file_name: &str,
) -> Vec<String> {
    warning_lines(cells, sheet_title, single, file_name)
}

#[allow(clippy::too_many_arguments)]
fn build_one(
    book: &Book,
    sheet: &Sheet,
    index: &SheetIndex<'_>,
    included: &[u32],
    by_columns: bool,
    title: &str,
    local_names: bool,
    tab_selected: bool,
    strings: &mut OutputStrings,
) -> Result<BuiltSheet> {
    let mut mapper = Mapper::new(included, by_columns, &sheet.name, title);
    for &(r1, c1, r2, c2) in &sheet.array_ranges {
        if map_bounds(r1, c1, r2, c2, &mapper).is_some() {
            return Err(Error::msg(format!(
                "保留区域涉及数组公式或数据表公式 {}，请先转换为值。",
                format_range(r1, c1, r2, c2)
            )));
        }
    }
    let mut placed: PlacedCells = BTreeMap::new();
    let mut ref_cells = Vec::new();
    for &axis in included {
        let Some(bucket) = index.by_axis.get(&axis) else {
            continue;
        };
        for &((row, col), cell) in bucket {
            let (new_row, new_col) = mapped_point(row, col, &mapper);
            if sheet.is_merge_slave(row, col) {
                if let Some(style) = cell.style {
                    let reference = format!("{}{new_row}", column_letter(new_col));
                    let xml = format!("<c r=\"{reference}\" s=\"{style}\"/>");
                    placed.insert((new_row, new_col), (xml, (row, col)));
                }
                continue;
            }
            let xml = render_cell(cell, new_row, new_col, &mut mapper, &mut ref_cells, strings)?;
            placed.insert((new_row, new_col), (xml, (row, col)));
        }
    }
    let mut merge_refs = Vec::new();
    for (r1, c1, r2, c2) in &sheet.merges {
        let Some((nr1, nc1, nr2, nc2)) = map_bounds(*r1, *c1, *r2, *c2, &mapper) else {
            continue;
        };
        let anchor_axis = if by_columns { *c1 } else { *r1 };
        if !mapper.mapping.contains_key(&anchor_axis) {
            if let Some(anchor) = sheet.cells.get(&(*r1, *c1)) {
                let xml = render_cell(anchor, nr1, nc1, &mut mapper, &mut ref_cells, strings)?;
                placed.insert((nr1, nc1), (xml, (*r1, *c1)));
            }
        }
        if nr1 != nr2 || nc1 != nc2 {
            merge_refs.push(format_range(nr1, nc1, nr2, nc2));
        }
    }
    let mut row_open = BTreeMap::new();
    for (old, open) in &sheet.rows {
        let new_row = if by_columns {
            Some(*old)
        } else {
            mapper.mapping.get(old).copied()
        };
        if let Some(new_row) = new_row {
            row_open.insert(new_row, rewrite_row_open(open, new_row));
        }
    }
    let cols_xml = if by_columns {
        Some(render_cols(&sheet.cols, &mapper))
    } else {
        sheet.cols_raw.clone()
    };
    let filter_xml = match &sheet.auto_filter {
        Some(filter) => render_filter(filter, &mapper, book, sheet, &placed)?,
        None => None,
    };
    let merges_xml = render_merges(&merge_refs);
    let cf_xml = render_conditionals(&sheet.conditionals, &mut mapper)?;
    let dv_xml = render_validations(&sheet.validations, &mut mapper)?;
    let (hyper_xml, hyper_rels) = render_hyperlinks(&sheet.hyperlinks, &placed, &mut mapper)?;
    let (comments_xml, vml_xml) = render_notes(sheet, &placed)?;
    let row_breaks = sheet
        .row_breaks
        .as_ref()
        .and_then(|item| render_breaks(item, &mapper));
    let col_breaks = sheet
        .col_breaks
        .as_ref()
        .and_then(|item| render_breaks(item, &mapper));
    let names = resolve_names(book, sheet, &mut mapper, local_names, filter_xml.is_some())?;
    let sheet_xml = render_sheet_xml(
        sheet,
        &placed,
        &row_open,
        cols_xml.as_deref(),
        filter_xml.as_deref(),
        merges_xml.as_deref(),
        &cf_xml,
        dv_xml.as_deref(),
        hyper_xml.as_deref(),
        row_breaks.as_deref(),
        col_breaks.as_deref(),
        vml_xml.is_some(),
        &mapper,
        tab_selected,
        local_names,
    );
    Ok(BuiltSheet {
        title: title.to_string(),
        xml: sheet_xml,
        names,
        ref_cells,
        comments_xml,
        vml_xml,
        hyper_rels,
    })
}

fn mapped_point(row: u32, col: u32, mapper: &Mapper) -> (u32, u32) {
    if mapper.by_columns {
        (row, mapper.mapping.get(&col).copied().unwrap_or(col))
    } else {
        (mapper.mapping.get(&row).copied().unwrap_or(row), col)
    }
}

fn render_cell(
    cell: &Cell,
    row: u32,
    col: u32,
    mapper: &mut Mapper,
    ref_cells: &mut Vec<String>,
    strings: &mut OutputStrings,
) -> Result<String> {
    let reference = format!("{}{row}", column_letter(col));
    let mut tag = parse_start_tag(&cell.open);
    set_attr(&mut tag.attrs, "r", reference.clone());
    remove_attr(&mut tag.attrs, "cm");
    remove_attr(&mut tag.attrs, "vm");
    tag.self_closing = false;
    if let Some(formula) = &cell.formula {
        if matches!(formula, FormulaKind::Array) {
            return Err(Error::msg("暂不支持数组公式或数据表公式，请先转换为值。"));
        }
        if let FormulaKind::BrokenShared(master_text) = formula {
            return Err(Error::msg(format!("无法安全解析公式：{master_text}")));
        }
        let text = match formula {
            FormulaKind::Normal(text) => text.clone(),
            FormulaKind::Shared { text, .. } => text.clone().unwrap_or_default(),
            FormulaKind::Array | FormulaKind::BrokenShared(_) => String::new(),
        };
        let mapped = mapper.formula(&text)?;
        let body = mapped.trim_start_matches('=').to_string();
        if body.contains("#REF!") {
            ref_cells.push(reference);
        }
        remove_attr(&mut tag.attrs, "t");
        let open = render_start_tag(&tag);
        return Ok(format!("{open}<f>{}</f></c>", escape_text(&body)));
    }
    if matches!(&cell.payload, CellPayload::Error(err) if err == "#REF!") {
        ref_cells.push(reference);
    }
    if let CellPayload::SharedString { index, element } = &cell.payload {
        let mut inner = cell.inner.clone();
        let new_index = strings.use_index(*index);
        inner.replace_range(element.clone(), &format!("<v>{new_index}</v>"));
        return Ok(format!("{}{inner}</c>", render_start_tag(&tag)));
    }
    if matches!(cell.payload, CellPayload::Empty) && attr(&tag.attrs, "t") == Some("s") {
        remove_attr(&mut tag.attrs, "t");
    }
    if cell.inner.is_empty() {
        tag.self_closing = true;
        return Ok(render_start_tag(&tag));
    }
    let open = render_start_tag(&tag);
    Ok(format!("{open}{}</c>", cell.inner))
}

fn rewrite_row_open(open: &str, row: u32) -> String {
    let mut tag = parse_start_tag(open);
    set_attr(&mut tag.attrs, "r", row.to_string());
    remove_attr(&mut tag.attrs, "spans");
    tag.self_closing = false;
    render_start_tag(&tag)
}

fn render_cols(cols: &[ColSpan], mapper: &Mapper) -> String {
    let mut by_col: BTreeMap<u32, AttrList> = BTreeMap::new();
    for span in cols {
        let lo = span.min.max(1);
        let hi = span.max.min(16384);
        if lo > hi {
            continue;
        }
        let left = bisect_left(&mapper.indices, lo);
        let right = bisect_right(&mapper.indices, hi);
        for &old_col in &mapper.indices[left..right] {
            if let Some(&new_col) = mapper.mapping.get(&old_col) {
                if (1..=16384).contains(&new_col) {
                    // One record per kept column. A merged min/max range is easy for Excel to
                    // read, but openpyxl only surfaces the first column of a range in its dict.
                    by_col.insert(new_col, span.attrs.clone());
                }
            }
        }
    }
    if by_col.is_empty() {
        return String::new();
    }
    let mut xml = String::from("<cols>");
    for (col, attrs) in by_col {
        let mut tag = StartTag {
            name: "col".into(),
            attrs,
            self_closing: true,
        };
        set_attr(&mut tag.attrs, "min", col.to_string());
        set_attr(&mut tag.attrs, "max", col.to_string());
        xml.push_str(&render_start_tag(&tag));
    }
    xml.push_str("</cols>");
    xml
}

fn map_bounds(r1: u32, c1: u32, r2: u32, c2: u32, mapper: &Mapper) -> Option<(u32, u32, u32, u32)> {
    if mapper.by_columns {
        let (nc1, nc2) = mapper.interval(c1, c2)?;
        Some((r1, nc1.min(nc2), r2, nc1.max(nc2)))
    } else {
        let (nr1, nr2) = mapper.interval(r1, r2)?;
        Some((nr1.min(nr2), c1, nr1.max(nr2), c2))
    }
}

fn format_range(r1: u32, c1: u32, r2: u32, c2: u32) -> String {
    let a = format!("{}{r1}", column_letter(c1));
    let b = format!("{}{r2}", column_letter(c2));
    if a == b {
        a
    } else {
        format!("{a}:{b}")
    }
}

fn range_bounds(text: &str) -> Option<(u32, u32, u32, u32)> {
    let body = text.rsplit_once('!').map(|(_, rest)| rest).unwrap_or(text);
    let (left, right) = body.split_once(':').unwrap_or((body, body));
    let a = parse_cell(&left.replace('$', ""))?;
    let b = parse_cell(&right.replace('$', ""))?;
    let c1 = column_index(&a.col)?;
    let c2 = column_index(&b.col)?;
    Some((a.row.min(b.row), c1.min(c2), a.row.max(b.row), c1.max(c2)))
}

fn map_sqref(sqref: &str, mapper: &Mapper) -> String {
    let mut parts = Vec::new();
    for piece in sqref.split_whitespace() {
        let Some((r1, c1, r2, c2)) = range_bounds(piece) else {
            continue;
        };
        let Some((nr1, nc1, nr2, nc2)) = map_bounds(r1, c1, r2, c2, mapper) else {
            continue;
        };
        parts.push(format_range(nr1, nc1, nr2, nc2));
    }
    parts.join(" ")
}

fn render_filter(
    filter: &AutoFilter,
    mapper: &Mapper,
    book: &Book,
    sheet: &Sheet,
    placed: &PlacedCells,
) -> Result<Option<String>> {
    let refer = map_sqref(&filter.refer, mapper);
    if refer.is_empty() {
        return Ok(None);
    }
    let mut columns = Vec::new();
    if mapper.by_columns {
        let old_start = range_bounds(&filter.refer)
            .map(|bounds| bounds.1)
            .unwrap_or(1);
        let new_start = range_bounds(&refer).map(|bounds| bounds.1).unwrap_or(1);
        for column in &filter.columns {
            let old_col = old_start + column.col_id;
            if let Some(new_col) = mapper.mapping.get(&old_col).copied() {
                let mut tag = parse_start_tag(&open_and_inner(&column.raw).0);
                set_attr(&mut tag.attrs, "colId", (new_col - new_start).to_string());
                let (open, inner) = open_and_inner(&column.raw);
                let _ = open;
                let rebuilt = if column.raw.trim_end().ends_with("/>") && inner.is_empty() {
                    tag.self_closing = true;
                    render_start_tag(&tag)
                } else {
                    tag.self_closing = false;
                    format!("{}{}</{}>", render_start_tag(&tag), inner, tag.name)
                };
                columns.push(rebuilt);
            }
        }
    } else {
        let (first, left, last, _) =
            range_bounds(&filter.refer).ok_or_else(|| Error::msg("无法识别筛选范围。"))?;
        for column in &filter.columns {
            let Some(values) = &column.values else {
                columns.push(column.raw.clone());
                continue;
            };
            let col = left
                .checked_add(column.col_id)
                .ok_or_else(|| Error::msg("无效的筛选列。"))?;
            let mut present = BTreeSet::new();
            for &row in &mapper.indices {
                if row <= first || row > last {
                    continue;
                }
                let Some((_, source)) = placed.get(&(mapper.mapping[&row], col)) else {
                    continue;
                };
                if let Some(cell) = sheet.cells.get(source) {
                    if let Some(text) = book.payload_value(cell).group_text() {
                        present.insert(text.to_lowercase());
                    }
                    if let CellPayload::Number(raw) = &cell.payload {
                        present.insert(raw.trim().to_lowercase());
                    }
                }
            }
            columns.push(values.retain_present(&column.raw, &present));
        }
    }
    let mut xml = format!(
        "<autoFilter ref=\"{}\">",
        crate::xmlutil::escape_attr(&refer)
    );
    for column in columns {
        xml.push_str(&column);
    }
    if let Some(sort) = &filter.sort_xml {
        if let Some(rendered) = render_sort_state(sort, &refer, mapper)? {
            xml.push_str(&rendered);
        }
    }
    xml.push_str("</autoFilter>");
    Ok(Some(xml))
}

fn render_sort_state(
    sort_xml: &str,
    fallback_ref: &str,
    mapper: &Mapper,
) -> Result<Option<String>> {
    let doc = roxmltree::Document::parse(sort_xml)?;
    let root = doc.root_element();
    let (open, _) = open_and_inner(sort_xml);
    let mut tag = parse_start_tag(&open);
    let mapped_ref = attr(&tag.attrs, "ref")
        .map(|old| map_sqref(old, mapper))
        .filter(|mapped| !mapped.is_empty())
        .unwrap_or_else(|| fallback_ref.to_string());
    set_attr(&mut tag.attrs, "ref", mapped_ref);
    let mut children_xml = String::new();
    for child in root.children().filter(|node| node.is_element()) {
        match child.tag_name().name() {
            "sortCondition" => {
                let raw = node_slice(sort_xml, child);
                let (cond_open, cond_inner) = open_and_inner(raw);
                let mut cond_tag = parse_start_tag(&cond_open);
                let Some(old_ref) = attr(&cond_tag.attrs, "ref") else {
                    continue;
                };
                let mapped = map_sqref(old_ref, mapper);
                if mapped.is_empty() {
                    continue;
                }
                set_attr(&mut cond_tag.attrs, "ref", mapped);
                if cond_inner.is_empty() {
                    cond_tag.self_closing = true;
                    children_xml.push_str(&render_start_tag(&cond_tag));
                } else {
                    cond_tag.self_closing = false;
                    children_xml.push_str(&format!(
                        "{}{}</{}>",
                        render_start_tag(&cond_tag),
                        cond_inner,
                        cond_tag.name
                    ));
                }
            }
            "extLst" => {
                children_xml.push_str(node_slice(sort_xml, child));
            }
            _ => {}
        }
    }
    if children_xml.is_empty() {
        tag.self_closing = true;
        Ok(Some(render_start_tag(&tag)))
    } else {
        tag.self_closing = false;
        Ok(Some(format!(
            "{}{}</{}>",
            render_start_tag(&tag),
            children_xml,
            tag.name
        )))
    }
}

fn render_merges(refs: &[String]) -> Option<String> {
    if refs.is_empty() {
        return None;
    }
    let mut xml = format!("<mergeCells count=\"{}\">", refs.len());
    for item in refs {
        xml.push_str(&format!("<mergeCell ref=\"{item}\"/>"));
    }
    xml.push_str("</mergeCells>");
    Some(xml)
}

fn render_conditionals(blocks: &[CfBlock], mapper: &mut Mapper) -> Result<String> {
    let mut xml = String::new();
    for block in blocks {
        let old_anchor = rule_origin(&block.sqref)?;
        for piece in block.sqref.split_whitespace() {
            let Some((r1, c1, r2, c2)) = range_bounds(piece) else {
                continue;
            };
            let Some((nr1, nc1, nr2, nc2)) = map_bounds(r1, c1, r2, c2, mapper) else {
                continue;
            };
            let new_anchor = first_retained_anchor(mapper, r1, c1);
            let sqref = format_range(nr1, nc1, nr2, nc2);
            xml.push_str(&format!("<conditionalFormatting sqref=\"{sqref}\">"));
            for rule in &block.rules {
                let rewritten = map_element_text(rule, "formula", |text| {
                    mapper.map_rule_formula(text, &old_anchor, &new_anchor)
                })?;
                xml.push_str(&rewrite_cfvo(&rewritten, mapper, &old_anchor, &new_anchor)?);
            }
            xml.push_str("</conditionalFormatting>");
        }
    }
    Ok(xml)
}

// A multi-area rule has one source formula relative to the first area, even
// when that entire area is absent from this output.
fn rule_origin(sqref: &str) -> Result<String> {
    let (row, col, _, _) = sqref
        .split_whitespace()
        .next()
        .and_then(range_bounds)
        .ok_or_else(|| Error::msg(format!("无法解析条件格式或数据验证区域：{sqref}")))?;
    Ok(format!("{}{row}", column_letter(col)))
}

fn first_retained_anchor(mapper: &Mapper, row: u32, col: u32) -> String {
    if mapper.by_columns {
        let pos = bisect_left(&mapper.indices, col).min(mapper.indices.len().saturating_sub(1));
        let retained = mapper.indices.get(pos).copied().unwrap_or(col);
        format!("{}{row}", column_letter(retained))
    } else {
        let pos = bisect_left(&mapper.indices, row).min(mapper.indices.len().saturating_sub(1));
        let retained = mapper.indices.get(pos).copied().unwrap_or(row);
        format!("{}{retained}", column_letter(col))
    }
}

fn rewrite_cfvo(
    xml: &str,
    mapper: &mut Mapper,
    old_anchor: &str,
    new_anchor: &str,
) -> Result<String> {
    let mut out = String::new();
    let mut rest = xml;
    while let Some(pos) = find_tag_start(rest, "cfvo") {
        out.push_str(&rest[..pos]);
        let after = &rest[pos..];
        let Some(end) = find_tag_end(after) else {
            out.push_str(after);
            return Ok(out);
        };
        let mut tag = parse_start_tag(&after[..=end]);
        if attr(&tag.attrs, "type") == Some("formula") {
            if let Some(value) = attr(&tag.attrs, "val").map(str::to_string) {
                let mapped = mapper.map_rule_formula(&value, old_anchor, new_anchor)?;
                set_attr(&mut tag.attrs, "val", mapped);
            }
        }
        out.push_str(&render_start_tag(&tag));
        rest = &after[end + 1..];
    }
    out.push_str(rest);
    Ok(out)
}

fn render_validations(raws: &[String], mapper: &mut Mapper) -> Result<Option<String>> {
    let mut items = Vec::new();
    for raw in raws {
        let tag = parse_start_tag(&open_and_inner(raw).0);
        let sqref = attr(&tag.attrs, "sqref").unwrap_or("").to_string();
        let old_anchor = rule_origin(&sqref)?;
        for piece in sqref.split_whitespace() {
            let Some((r1, c1, r2, c2)) = range_bounds(piece) else {
                continue;
            };
            let Some((nr1, nc1, nr2, nc2)) = map_bounds(r1, c1, r2, c2, mapper) else {
                continue;
            };
            let new_anchor = first_retained_anchor(mapper, r1, c1);
            let mut element = map_element_text(raw, "formula1", |text| {
                mapper.map_rule_formula(text, &old_anchor, &new_anchor)
            })?;
            element = map_element_text(&element, "formula2", |text| {
                mapper.map_rule_formula(text, &old_anchor, &new_anchor)
            })?;
            let (open, inner) = open_and_inner(&element);
            let mut tag = parse_start_tag(&open);
            set_attr(&mut tag.attrs, "sqref", format_range(nr1, nc1, nr2, nc2));
            tag.self_closing = false;
            items.push(format!(
                "{}{}</{}>",
                render_start_tag(&tag),
                inner,
                tag.name
            ));
        }
    }
    if items.is_empty() {
        return Ok(None);
    }
    let mut xml = format!("<dataValidations count=\"{}\">", items.len());
    for item in items {
        xml.push_str(&item);
    }
    xml.push_str("</dataValidations>");
    Ok(Some(xml))
}

fn render_hyperlinks(
    links: &[Hyperlink],
    placed: &PlacedCells,
    mapper: &mut Mapper,
) -> Result<(Option<String>, HyperRels)> {
    let winners: HashMap<(u32, u32), (u32, u32)> = placed
        .iter()
        .map(|((row, col), (_, source))| (*source, (*row, *col)))
        .collect();
    let mut xml = String::from("<hyperlinks>");
    let mut rels = Vec::new();
    let mut count = 0usize;
    for link in links {
        let Some((row, col)) = winners.get(&(link.row, link.col)).copied() else {
            continue;
        };
        count += 1;
        let mut tag = StartTag {
            name: "hyperlink".into(),
            attrs: vec![("ref".into(), format!("{}{row}", column_letter(col)))],
            self_closing: true,
        };
        if let Some(location) = &link.location {
            let mapped = mapper.hyperlink(location)?;
            set_attr(&mut tag.attrs, "location", mapped);
        }
        if let Some(target) = &link.target {
            let mapped = map_hyper_target(target, mapper)?;
            let id = format!("rIdH{count}");
            set_attr(&mut tag.attrs, "r:id", id.clone());
            rels.push((id, mapped));
        }
        if let Some(tooltip) = &link.tooltip {
            set_attr(&mut tag.attrs, "tooltip", tooltip.clone());
        }
        if let Some(display) = &link.display {
            set_attr(&mut tag.attrs, "display", display.clone());
        }
        xml.push_str(&render_start_tag(&tag));
    }
    xml.push_str("</hyperlinks>");
    if count == 0 {
        Ok((None, Vec::new()))
    } else {
        Ok((Some(xml), rels))
    }
}

fn map_hyper_target(target: &str, mapper: &mut Mapper) -> Result<String> {
    if let Some(rest) = target.strip_prefix('#') {
        let mapped = mapper.hyperlink(rest)?;
        if mapped == "#REF!" {
            Ok("#REF!".to_string())
        } else {
            Ok(format!("#{mapped}"))
        }
    } else if target.contains('!') {
        mapper.hyperlink(target)
    } else {
        Ok(target.to_string())
    }
}

fn render_notes(sheet: &Sheet, placed: &PlacedCells) -> Result<(Option<String>, Option<String>)> {
    let winners: HashMap<(u32, u32), (u32, u32)> = placed
        .iter()
        .map(|((row, col), (_, source))| (*source, (*row, *col)))
        .collect();
    let kept: Vec<(Note, u32, u32)> = sheet
        .notes
        .iter()
        .filter_map(|note| {
            winners
                .get(&(note.row, note.col))
                .map(|(row, col)| (note.clone(), *row, *col))
        })
        .collect();
    if kept.is_empty() {
        return Ok((None, None));
    }
    let mut authors = String::from("<authors>");
    let mut author_ids = HashMap::new();
    let mut list = sheet.comment_list_open.clone();
    for (note, row, col) in &kept {
        let (open, inner) = open_and_inner(&note.raw);
        let mut tag = parse_start_tag(&open);
        let source_id = attr(&tag.attrs, "authorId")
            .and_then(|value| value.parse::<usize>().ok())
            .filter(|&id| id < sheet.authors.len())
            .ok_or_else(|| Error::msg("批注作者索引无效，无法确认应保留的作者。"))?;
        let next_id = author_ids.len();
        let id = author_ids.entry(source_id).or_insert_with(|| {
            let author = &sheet.authors[source_id];
            authors.push_str(&format!("<author>{}</author>", escape_text(author)));
            next_id
        });
        set_attr(&mut tag.attrs, "authorId", id.to_string());
        set_attr(
            &mut tag.attrs,
            "ref",
            format!("{}{row}", column_letter(*col)),
        );
        tag.self_closing = false;
        list.push_str(&render_start_tag(&tag));
        list.push_str(&inner);
        list.push_str(&format!("</{}>", tag.name));
    }
    authors.push_str("</authors>");
    list.push_str("</commentList>");
    let root = ensure_xmlns_r(&sheet.comments_open);
    let comments = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>{root}{authors}{list}</comments>"
    );
    let vml = sheet.vml.as_ref().map(|vml| rewrite_vml(vml, &kept));
    Ok((Some(comments), vml))
}

fn rewrite_vml(vml: &str, kept: &[(Note, u32, u32)]) -> String {
    let dest_map: HashMap<(u32, u32), (u32, u32)> = kept
        .iter()
        .map(|(note, new_row, new_col)| {
            (
                (note.row.saturating_sub(1), note.col.saturating_sub(1)),
                (new_row.saturating_sub(1), new_col.saturating_sub(1)),
            )
        })
        .collect();
    let shapes = shape_spans(vml);
    let mut out = String::with_capacity(vml.len());
    let mut cursor = 0usize;
    for (start, end) in shapes {
        out.push_str(&vml[cursor..start]);
        let shape = &vml[start..end];
        match (
            extract_tagged_u32(shape, "Row"),
            extract_tagged_u32(shape, "Column"),
        ) {
            (Some(old_row), Some(old_col)) => {
                if let Some(&(new_row, new_col)) = dest_map.get(&(old_row, old_col)) {
                    let d_row = i64::from(new_row) - i64::from(old_row);
                    let d_col = i64::from(new_col) - i64::from(old_col);
                    let updated = update_vml_shape(shape, new_row, new_col, d_row, d_col);
                    out.push_str(&updated);
                }
            }
            _ => {
                out.push_str(shape);
            }
        }
        cursor = end;
    }
    out.push_str(&vml[cursor..]);
    out
}

fn shape_spans(vml: &str) -> Vec<(usize, usize)> {
    let mut spans = Vec::new();
    let bytes = vml.as_bytes();
    let mut i = 0;
    while i + 6 < bytes.len() {
        if bytes[i] == b'<' {
            let rest = &vml[i + 1..];
            let name_end = rest
                .find(|ch: char| ch.is_whitespace() || ch == '>' || ch == '/')
                .unwrap_or(0);
            let name = &rest[..name_end];
            let local = local_name(name);
            if local == "shape" {
                let close = format!("</{name}>");
                if let Some(rel) = vml[i..].find(&close) {
                    let end = i + rel + close.len();
                    spans.push((i, end));
                    i = end;
                    continue;
                }
            }
        }
        i += 1;
    }
    spans
}

fn find_tagged_text_span(xml: &str, tag: &str) -> Option<(usize, usize)> {
    let mut i = 0;
    while let Some(rel) = xml[i..].find('<') {
        let pos = i + rel;
        let rest = &xml[pos + 1..];
        if rest.starts_with('/') || rest.starts_with('!') || rest.starts_with('?') {
            i = pos + 1;
            continue;
        }
        let name_end = rest
            .find(|ch: char| ch.is_whitespace() || ch == '>' || ch == '/')
            .unwrap_or(rest.len());
        let name = &rest[..name_end];
        if local_name(name) == tag {
            let gt = find_tag_end(&xml[pos..])?;
            let open_end = pos + gt;
            if xml[pos..open_end].trim_end().ends_with('/') {
                return None;
            }
            let content_start = open_end + 1;
            let close_token = format!("</{name}>");
            let close_rel = xml[content_start..].find(&close_token)?;
            return Some((content_start, content_start + close_rel));
        }
        i = pos + 1;
    }
    None
}

fn extract_tagged_u32(xml: &str, tag: &str) -> Option<u32> {
    let (start, end) = find_tagged_text_span(xml, tag)?;
    xml[start..end].trim().parse::<u32>().ok()
}

fn replace_tagged_text(xml: &str, tag: &str, replacement: &str) -> String {
    let Some((start, end)) = find_tagged_text_span(xml, tag) else {
        return xml.to_string();
    };
    format!("{}{replacement}{}", &xml[..start], &xml[end..])
}

fn update_vml_shape(shape: &str, new_row: u32, new_col: u32, d_row: i64, d_col: i64) -> String {
    let mut out = replace_tagged_text(shape, "Row", &new_row.to_string());
    out = replace_tagged_text(&out, "Column", &new_col.to_string());
    if (d_row != 0 || d_col != 0) && find_tagged_text_span(&out, "Anchor").is_some() {
        if let Some((start, end)) = find_tagged_text_span(&out, "Anchor") {
            let nums: Option<Vec<i64>> = out[start..end]
                .split(',')
                .map(|part| part.trim().parse::<i64>().ok())
                .collect();
            if let Some(mut values) = nums {
                if values.len() == 8 {
                    let col_span = (values[4] - values[0]).max(0);
                    let row_span = (values[6] - values[2]).max(0);
                    let from_col = (values[0] + d_col).max(0);
                    let from_row = (values[2] + d_row).max(0);
                    values[0] = from_col;
                    values[4] = from_col + col_span;
                    values[2] = from_row;
                    values[6] = from_row + row_span;
                    let rendered = values
                        .iter()
                        .map(i64::to_string)
                        .collect::<Vec<_>>()
                        .join(", ");
                    out = format!("{}{rendered}{}", &out[..start], &out[end..]);
                }
            }
        }
    }
    out
}

fn render_breaks(breaks: &PageBreaks, mapper: &Mapper) -> Option<String> {
    let adjust = breaks.rows != mapper.by_columns;
    if !adjust {
        return Some(breaks.raw.clone());
    }
    let mut kept: Vec<(u32, Vec<(String, String)>)> = Vec::new();
    for (id, attrs) in &breaks.items {
        let index = bisect_right(&mapper.indices, *id);
        if index > 0 && index < mapper.indices.len() {
            let new_id = index as u32;
            if kept.last().map(|(prev, _)| *prev) != Some(new_id) {
                kept.push((new_id, attrs.clone()));
            }
        }
    }
    if kept.is_empty() {
        return None;
    }
    let name = if breaks.rows {
        "rowBreaks"
    } else {
        "colBreaks"
    };
    let mut xml = format!(
        "<{name} count=\"{}\" manualBreakCount=\"{}\">",
        kept.len(),
        kept.len()
    );
    for (id, attrs) in kept {
        let mut tag = StartTag {
            name: "brk".into(),
            attrs,
            self_closing: true,
        };
        set_attr(&mut tag.attrs, "id", id.to_string());
        xml.push_str(&render_start_tag(&tag));
    }
    xml.push_str(&format!("</{name}>"));
    Some(xml)
}

fn resolve_names(
    book: &Book,
    sheet: &Sheet,
    mapper: &mut Mapper,
    local_names: bool,
    keep_filter: bool,
) -> Result<Vec<DefinedName>> {
    let mut available: HashMap<String, DefinedName> = HashMap::new();
    for name in &book.defined_names {
        if name.local_sheet.is_none() {
            available.insert(name.name.to_lowercase(), name.clone());
        }
    }
    for name in &book.defined_names {
        if name.local_sheet == Some(sheet.index) {
            available.insert(name.name.to_lowercase(), name.clone());
        }
    }
    let mut emitted = Vec::new();
    let mut emitted_keys = BTreeSet::new();
    for special in [
        "_xlnm.Print_Titles",
        "_xlnm.Print_Area",
        "_xlnm._FilterDatabase",
    ] {
        if special == "_xlnm._FilterDatabase" && !keep_filter {
            continue;
        }
        if let Some(def) = available.get(&special.to_lowercase()) {
            let text = mapper.formula(&def.text)?;
            let valid_parts: Vec<&str> = split_top_level_commas(&text)
                .into_iter()
                .map(str::trim)
                .filter(|part| {
                    !part.is_empty()
                        && *part != "#REF!"
                        && *part != "=#REF!"
                        && !part.ends_with("!#REF!")
                })
                .collect();
            if valid_parts.is_empty() {
                continue;
            }
            let cleaned = valid_parts.join(",");
            emitted_keys.insert(def.name.to_lowercase());
            emitted.push(DefinedName {
                name: def.name.clone(),
                text: cleaned,
                local_sheet: Some(0),
                hidden: def.hidden || special == "_xlnm._FilterDatabase",
            });
        }
    }
    let mut processed = BTreeSet::new();
    loop {
        let next = mapper
            .names
            .iter()
            .find(|name| !processed.contains(*name))
            .cloned();
        let Some(next) = next else { break };
        processed.insert(next.clone());
        if emitted_keys.contains(&next.to_lowercase()) || next.to_lowercase().starts_with("_xlnm.")
        {
            continue;
        }
        let Some(def) = available.get(&next.to_lowercase()) else {
            return Err(Error::msg(format!(
                "无法解析公式中的名称：{next}。请先转换为普通单元格引用或值。"
            )));
        };
        let text = mapper.formula(&def.text)?;
        let local = local_names || def.local_sheet.is_some();
        emitted_keys.insert(def.name.to_lowercase());
        emitted.push(DefinedName {
            name: def.name.clone(),
            text,
            local_sheet: if local { Some(0) } else { None },
            hidden: def.hidden,
        });
    }
    Ok(emitted)
}

fn split_top_level_commas(text: &str) -> Vec<&str> {
    let mut parts = Vec::new();
    let bytes = text.as_bytes();
    let mut start = 0;
    let mut in_quote = false;
    let mut i = 0;
    while i < bytes.len() {
        match bytes[i] {
            b'\'' => {
                if in_quote && bytes.get(i + 1) == Some(&b'\'') {
                    i += 2;
                    continue;
                }
                in_quote = !in_quote;
            }
            b',' if !in_quote => {
                parts.push(&text[start..i]);
                start = i + 1;
            }
            _ => {}
        }
        i += 1;
    }
    parts.push(&text[start..]);
    parts
}

fn strip_code_name(sheet_pr: &str) -> String {
    let (open, inner) = open_and_inner(sheet_pr);
    let mut tag = parse_start_tag(&open);
    remove_attr(&mut tag.attrs, "codeName");
    if inner.is_empty() && open.trim_end().ends_with("/>") {
        tag.self_closing = true;
        render_start_tag(&tag)
    } else {
        tag.self_closing = false;
        format!("{}{}</{}>", render_start_tag(&tag), inner, tag.name)
    }
}

#[allow(clippy::too_many_arguments)]
fn render_sheet_xml(
    sheet: &Sheet,
    placed: &PlacedCells,
    row_open: &BTreeMap<u32, String>,
    cols_xml: Option<&str>,
    filter_xml: Option<&str>,
    merges_xml: Option<&str>,
    cf_xml: &str,
    dv_xml: Option<&str>,
    hyper_xml: Option<&str>,
    row_breaks: Option<&str>,
    col_breaks: Option<&str>,
    has_vml: bool,
    mapper: &Mapper,
    tab_selected: bool,
    strip_sheet_code_name: bool,
) -> String {
    let mut xml = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    xml.push_str(&ensure_xmlns_r(&sheet.root_open));
    if let Some(sheet_pr) = &sheet.sheet_pr {
        if strip_sheet_code_name {
            xml.push_str(&strip_code_name(sheet_pr));
        } else {
            xml.push_str(sheet_pr);
        }
    }
    xml.push_str(&format!("<dimension ref=\"{}\"/>", dimension_ref(placed)));
    xml.push_str(&render_views(sheet, mapper, tab_selected));
    if let Some(format) = &sheet.sheet_format {
        xml.push_str(format);
    }
    if let Some(cols) = cols_xml {
        if !cols.is_empty() {
            xml.push_str(cols);
        }
    }
    xml.push_str(&render_sheet_data(placed, row_open));
    if let Some(calc) = &sheet.sheet_calc {
        xml.push_str(calc);
    }
    if let Some(protection) = &sheet.protection {
        xml.push_str(protection);
    }
    if let Some(filter) = filter_xml {
        xml.push_str(filter);
    }
    if let Some(merges) = merges_xml {
        xml.push_str(merges);
    }
    if let Some(phonetic) = &sheet.phonetic {
        xml.push_str(phonetic);
    }
    xml.push_str(cf_xml);
    if let Some(dv) = dv_xml {
        xml.push_str(dv);
    }
    if let Some(hyper) = hyper_xml {
        xml.push_str(hyper);
    }
    if let Some(options) = &sheet.print_options {
        xml.push_str(options);
    }
    if let Some(margins) = &sheet.page_margins {
        xml.push_str(margins);
    }
    if let Some(setup) = &sheet.page_setup {
        xml.push_str(setup);
    }
    if let Some(header) = &sheet.header_footer {
        xml.push_str(header);
    }
    if let Some(breaks) = row_breaks {
        xml.push_str(breaks);
    }
    if let Some(breaks) = col_breaks {
        xml.push_str(breaks);
    }
    if let Some(custom_props) = &sheet.custom_properties {
        xml.push_str(custom_props);
    }
    if let Some(ignored) = &sheet.ignored_errors {
        xml.push_str(ignored);
    }
    if has_vml {
        xml.push_str("<legacyDrawing r:id=\"rIdVml\"/>");
    }
    if let Some(ext) = &sheet.ext_lst {
        xml.push_str(ext);
    }
    xml.push_str("</worksheet>");
    xml
}

fn dimension_ref(placed: &PlacedCells) -> String {
    let Some(((row, col), _)) = placed.iter().next() else {
        return "A1".to_string();
    };
    let mut min_r = *row;
    let mut min_c = *col;
    let mut max_r = *row;
    let mut max_c = *col;
    for (row, col) in placed.keys() {
        min_r = min_r.min(*row);
        min_c = min_c.min(*col);
        max_r = max_r.max(*row);
        max_c = max_c.max(*col);
    }
    format_range(min_r, min_c, max_r, max_c)
}

fn render_views(sheet: &Sheet, mapper: &Mapper, tab_selected: bool) -> String {
    let mut attrs = sheet
        .view_attrs
        .iter()
        .filter(|(name, _)| !matches!(name.as_str(), "tabSelected" | "topLeftCell"))
        .cloned()
        .collect::<Vec<_>>();
    set_attr(
        &mut attrs,
        "tabSelected",
        if tab_selected { "1" } else { "0" },
    );
    let view_id = attr(&attrs, "workbookViewId").unwrap_or("0").to_string();
    set_attr(&mut attrs, "workbookViewId", view_id);
    let mut xml = format!("<sheetViews><sheetView{}>", render_attrs(&attrs));
    if let Some((row, col)) = sheet.freeze {
        let (row, col) = if mapper.by_columns {
            (row, bisect_left(&mapper.indices, col) as u32 + 1)
        } else {
            (bisect_left(&mapper.indices, row) as u32 + 1, col)
        };
        let x_split = col.saturating_sub(1);
        let y_split = row.saturating_sub(1);
        if x_split == 0 && y_split == 0 {
            xml.push_str("<selection activeCell=\"A1\" sqref=\"A1\"/>");
        } else {
            let cell = format!("{}{row}", column_letter(col));
            let pane = match (x_split > 0, y_split > 0) {
                (true, true) => "bottomRight",
                (true, false) => "topRight",
                (false, true) => "bottomLeft",
                (false, false) => "bottomRight",
            };
            xml.push_str(&format!(
                "<pane xSplit=\"{x_split}\" ySplit=\"{y_split}\" topLeftCell=\"{cell}\" activePane=\"{pane}\" state=\"frozen\"/>"
            ));
            xml.push_str(&format!(
                "<selection pane=\"{pane}\" activeCell=\"{cell}\" sqref=\"{cell}\"/>"
            ));
        }
    } else {
        xml.push_str("<selection activeCell=\"A1\" sqref=\"A1\"/>");
    }
    xml.push_str("</sheetView></sheetViews>");
    xml
}

fn render_attrs(attrs: &[(String, String)]) -> String {
    let mut out = String::new();
    for (name, value) in attrs {
        out.push(' ');
        out.push_str(name);
        out.push_str("=\"");
        out.push_str(&crate::xmlutil::escape_attr(value));
        out.push('"');
    }
    out
}

fn render_sheet_data(placed: &PlacedCells, row_open: &BTreeMap<u32, String>) -> String {
    let mut rows: BTreeSet<u32> = row_open.keys().copied().collect();
    rows.extend(placed.keys().map(|(row, _)| *row));
    let mut xml = String::from("<sheetData>");
    for row in rows {
        let open = row_open
            .get(&row)
            .cloned()
            .unwrap_or_else(|| format!("<row r=\"{row}\">"));
        xml.push_str(&open);
        for (_, (cell_xml, _)) in placed.range((row, 0)..=(row, u32::MAX)) {
            xml.push_str(cell_xml);
        }
        xml.push_str("</row>");
    }
    xml.push_str("</sheetData>");
    xml
}

fn package(book: &Book, sheets: &[BuiltSheet], strings: &OutputStrings) -> Result<Vec<u8>> {
    let shared_xml = strings.to_xml(book.shared_strings.as_ref())?;
    let has_strings = shared_xml.is_some();
    let mut files: Vec<(String, Vec<u8>)> = Vec::new();
    files.push((
        "[Content_Types].xml".into(),
        content_types(book, sheets, has_strings).into_bytes(),
    ));
    if let Some(xml) = shared_xml {
        files.push(("xl/sharedStrings.xml".into(), xml.into_bytes()));
    }
    if let Some((path, bytes)) = &book.theme {
        files.push((path.clone(), bytes.clone()));
    }
    if let Some(core) = &book.core_xml {
        files.push(("docProps/core.xml".into(), core.clone()));
    }
    files.push(("docProps/app.xml".into(), app_xml(sheets).into_bytes()));
    let mut workbook_names = Vec::new();
    for (index, sheet) in sheets.iter().enumerate() {
        let path = format!("xl/worksheets/sheet{}.xml", index + 1);
        files.push((path, sheet.xml.clone().into_bytes()));
        if let Some(comments) = &sheet.comments_xml {
            files.push((
                format!("xl/comments/comment{}.xml", index + 1),
                comments.clone().into_bytes(),
            ));
        }
        if let Some(vml) = &sheet.vml_xml {
            files.push((
                format!("xl/drawings/vmlDrawing{}.vml", index + 1),
                vml.clone().into_bytes(),
            ));
        }
        let rels = sheet_rels(sheet, index);
        if !rels.is_empty() {
            files.push((
                format!("xl/worksheets/_rels/sheet{}.xml.rels", index + 1),
                rels.into_bytes(),
            ));
        }
        for name in &sheet.names {
            let mut copy = name.clone();
            if copy.local_sheet.is_some() {
                copy.local_sheet = Some(index as u32);
            }
            workbook_names.push(copy);
        }
    }
    files.push((
        "xl/workbook.xml".into(),
        workbook_xml(book, sheets, &workbook_names).into_bytes(),
    ));
    files.push((
        "xl/_rels/workbook.xml.rels".into(),
        workbook_rels(book, sheets.len(), has_strings).into_bytes(),
    ));
    files.push((
        "_rels/.rels".into(),
        root_rels(book.core_xml.is_some()).into_bytes(),
    ));
    // Reject malformed parts (including unbound prefixes) before publishing.
    // Reuse this parse to collect styles across all selected groups.
    let mut styles = output_styles::StyleUsage::default();
    for (name, data) in &files {
        if name.ends_with(".xml") || name.ends_with(".rels") {
            let text = std::str::from_utf8(data)
                .map_err(|_| Error::msg(format!("输出部件 {name} 不是有效的 UTF-8 XML。")))?;
            let doc = roxmltree::Document::parse(text)
                .map_err(|err| Error::msg(format!("输出部件 {name} 的 XML 无效：{err}")))?;
            if name.starts_with("xl/worksheets/sheet") {
                styles.include_sheet(doc.root_element());
            }
        }
    }
    files.push((
        "xl/styles.xml".into(),
        styles.render(&to_text(&book.styles_xml)?)?,
    ));
    zip_store(&files)
}

fn content_types(book: &Book, sheets: &[BuiltSheet], has_strings: bool) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>",
    );
    xml.push_str("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
    xml.push_str("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
    if has_strings {
        xml.push_str("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
    }
    if let Some((path, _)) = &book.theme {
        xml.push_str(&format!(
            "<Override PartName=\"/{path}\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>"
        ));
    }
    if book.core_xml.is_some() {
        xml.push_str("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>");
    }
    xml.push_str("<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
    for (index, sheet) in sheets.iter().enumerate() {
        xml.push_str(&format!(
            "<Override PartName=\"/xl/worksheets/sheet{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>",
            index + 1
        ));
        if sheet.comments_xml.is_some() {
            xml.push_str(&format!(
                "<Override PartName=\"/xl/comments/comment{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"/>",
                index + 1
            ));
        }
    }
    xml.push_str("</Types>");
    xml
}

fn sheet_rels(sheet: &BuiltSheet, index: usize) -> String {
    let mut rels = Vec::new();
    for (id, target) in &sheet.hyper_rels {
        rels.push(format!(
            "<Relationship Id=\"{id}\" Type=\"{NS_REL_HYPER}\" Target=\"{}\" TargetMode=\"External\"/>",
            crate::xmlutil::escape_attr(target)
        ));
    }
    if sheet.comments_xml.is_some() {
        rels.push(format!(
            "<Relationship Id=\"rIdComments\" Type=\"{NS_REL_COMMENTS}\" Target=\"../comments/comment{}.xml\"/>",
            index + 1
        ));
    }
    if sheet.vml_xml.is_some() {
        rels.push(format!(
            "<Relationship Id=\"rIdVml\" Type=\"{NS_REL_VML}\" Target=\"../drawings/vmlDrawing{}.vml\"/>",
            index + 1
        ));
    }
    if rels.is_empty() {
        return String::new();
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{NS_PKG_REL}\">{}</Relationships>",
        rels.join("")
    )
}

fn workbook_xml(book: &Book, sheets: &[BuiltSheet], names: &[DefinedName]) -> String {
    let mut xml = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    xml.push_str(&ensure_xmlns_r(&book.bits.root_open));
    if let Some(version) = &book.bits.file_version {
        xml.push_str(version);
    }
    if let Some(sharing) = &book.bits.file_sharing {
        xml.push_str(sharing);
    }
    if let Some(pr) = &book.bits.workbook_pr {
        xml.push_str(pr);
    } else if book.epoch_1904 {
        xml.push_str("<workbookPr date1904=\"1\"/>");
    } else {
        xml.push_str("<workbookPr/>");
    }
    if let Some(protection) = &book.bits.protection {
        xml.push_str(protection);
    }
    xml.push_str("<bookViews><workbookView activeTab=\"0\" firstSheet=\"0\"/></bookViews><sheets>");
    for (index, sheet) in sheets.iter().enumerate() {
        xml.push_str(&format!(
            "<sheet name=\"{}\" sheetId=\"{}\" state=\"visible\" r:id=\"rId{}\"/>",
            crate::xmlutil::escape_attr(&sheet.title),
            index + 1,
            index + 1
        ));
    }
    xml.push_str("</sheets>");
    if !names.is_empty() {
        xml.push_str("<definedNames>");
        for name in names {
            let local = name
                .local_sheet
                .map(|id| format!(" localSheetId=\"{id}\""))
                .unwrap_or_default();
            let hidden = if name.hidden { " hidden=\"1\"" } else { "" };
            xml.push_str(&format!(
                "<definedName name=\"{}\"{local}{hidden}>{}</definedName>",
                crate::xmlutil::escape_attr(&name.name),
                escape_text(&name.text)
            ));
        }
        xml.push_str("</definedNames>");
    }
    let calc_id = book
        .bits
        .calc_id
        .as_deref()
        .map(|id| format!(" calcId=\"{}\"", crate::xmlutil::escape_attr(id)))
        .unwrap_or_default();
    xml.push_str(&format!(
        "<calcPr{calc_id} calcMode=\"auto\" fullCalcOnLoad=\"1\" forceFullCalc=\"1\"/>"
    ));
    if let Some(ext) = &book.bits.ext_lst {
        xml.push_str(ext);
    }
    xml.push_str("</workbook>");
    xml
}

fn workbook_rels(book: &Book, sheet_count: usize, has_strings: bool) -> String {
    let mut rels = Vec::new();
    for index in 0..sheet_count {
        rels.push(format!(
            "<Relationship Id=\"rId{}\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet{}.xml\"/>",
            index + 1,
            index + 1
        ));
    }
    let mut next = sheet_count + 1;
    rels.push(format!(
        "<Relationship Id=\"rId{next}\" Type=\"{NS_REL_STYLES}\" Target=\"styles.xml\"/>"
    ));
    next += 1;
    if has_strings {
        rels.push(format!(
            "<Relationship Id=\"rId{next}\" Type=\"{NS_REL_SST}\" Target=\"sharedStrings.xml\"/>"
        ));
        next += 1;
    }
    if let Some((path, _)) = &book.theme {
        let target = path.strip_prefix("xl/").unwrap_or(path);
        rels.push(format!(
            "<Relationship Id=\"rId{next}\" Type=\"{NS_REL_THEME}\" Target=\"{target}\"/>"
        ));
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{NS_PKG_REL}\">{}</Relationships>",
        rels.join("")
    )
}

fn root_rels(has_core: bool) -> String {
    let mut rels = vec![format!(
        "<Relationship Id=\"rId1\" Type=\"{NS_OFFICE_DOC}\" Target=\"xl/workbook.xml\"/>"
    )];
    let mut next = 2;
    if has_core {
        rels.push(format!(
            "<Relationship Id=\"rId{next}\" Type=\"{NS_CORE}\" Target=\"docProps/core.xml\"/>"
        ));
        next += 1;
    }
    rels.push(format!(
        "<Relationship Id=\"rId{next}\" Type=\"{NS_APP}\" Target=\"docProps/app.xml\"/>"
    ));
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{NS_PKG_REL}\">{}</Relationships>",
        rels.join("")
    )
}

fn app_xml(sheets: &[BuiltSheet]) -> String {
    let titles = sheets
        .iter()
        .map(|sheet| format!("<vt:lpstr>{}</vt:lpstr>", escape_text(&sheet.title)))
        .collect::<String>();
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Application>Excel 拆表工具</Application><HeadingPairs><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>工作表</vt:lpstr></vt:variant><vt:variant><vt:i4>{}</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size=\"{}\" baseType=\"lpstr\">{titles}</vt:vector></TitlesOfParts></Properties>",
        sheets.len(),
        sheets.len()
    )
}

fn minimal_styles() -> String {
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs></styleSheet>".into()
}

fn zip_store(files: &[(String, Vec<u8>)]) -> Result<Vec<u8>> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for (name, bytes) in files {
        zip.start_file(name.replace('\\', "/"), options)?;
        zip.write_all(bytes)?;
    }
    Ok(zip.finish()?.into_inner())
}

fn unzip(bytes: &[u8]) -> Result<HashMap<String, Vec<u8>>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes.to_vec()))?;
    let mut parts = HashMap::new();
    for index in 0..archive.len() {
        let mut file = archive.by_index(index)?;
        if file.is_dir() {
            continue;
        }
        let name = file.name().replace('\\', "/");
        let mut buf = Vec::new();
        file.read_to_end(&mut buf)?;
        parts.insert(name, buf);
    }
    Ok(parts)
}

fn to_text(bytes: &[u8]) -> Result<String> {
    let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(bytes);
    String::from_utf8(bytes.to_vec()).map_err(|_| Error::msg("工作簿包含无法按 UTF-8 读取的 XML。"))
}

fn find_workbook(parts: &HashMap<String, Vec<u8>>) -> Result<String> {
    if let Some(rels) = parts.get("_rels/.rels") {
        for rel in parse_rels(&to_text(rels)?) {
            if rel.kind == NS_OFFICE_DOC {
                return Ok(rel.target.trim_start_matches('/').to_string());
            }
        }
    }
    if parts.contains_key("xl/workbook.xml") {
        Ok("xl/workbook.xml".into())
    } else {
        Err(Error::msg("文件不是可读取的 xlsx 工作簿。"))
    }
}

struct Rel {
    id: String,
    kind: String,
    target: String,
}

fn parse_rels(xml: &str) -> Vec<Rel> {
    let Ok(doc) = roxmltree::Document::parse(xml) else {
        return Vec::new();
    };
    doc.descendants()
        .filter(|node| node.is_element() && node.tag_name().name() == "Relationship")
        .map(|node| Rel {
            id: node.attribute("Id").unwrap_or("").to_string(),
            kind: node.attribute("Type").unwrap_or("").to_string(),
            target: node.attribute("Target").unwrap_or("").to_string(),
        })
        .collect()
}

fn rels_of_package(parts: &HashMap<String, Vec<u8>>) -> Vec<Rel> {
    parts
        .get("_rels/.rels")
        .and_then(|bytes| to_text(bytes).ok())
        .map(|xml| parse_rels(&xml))
        .unwrap_or_default()
}

fn rels_for(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((dir, name)) => format!("{dir}/_rels/{name}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

fn resolve_target(base: &str, target: &str) -> String {
    if let Some(stripped) = target.strip_prefix('/') {
        return stripped.to_string();
    }
    let mut parts: Vec<&str> = base
        .rsplit_once('/')
        .map(|(dir, _)| dir.split('/').collect())
        .unwrap_or_default();
    for piece in target.split('/') {
        match piece {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            other => parts.push(other),
        }
    }
    parts.join("/")
}

fn rel_target(rels: &[Rel], kind: &str) -> Option<String> {
    rels.iter()
        .find(|rel| rel.kind == kind)
        .map(|rel| rel.target.clone())
}

fn node_slice<'a>(xml: &'a str, node: Node<'_, 'a>) -> &'a str {
    &xml[node.range()]
}

fn parse_defined_names(node: Node) -> Vec<DefinedName> {
    node.children()
        .filter(|child| child.is_element() && child.tag_name().name() == "definedName")
        .map(|child| DefinedName {
            name: child.attribute("name").unwrap_or("").to_string(),
            text: child.text().unwrap_or("").to_string(),
            local_sheet: child
                .attribute("localSheetId")
                .and_then(|text| text.parse().ok()),
            hidden: matches!(child.attribute("hidden"), Some("1") | Some("true")),
        })
        .collect()
}

fn parse_style_formats(xml: &str) -> (Vec<u32>, HashMap<u32, String>) {
    let Ok(doc) = roxmltree::Document::parse(xml) else {
        return (vec![0], HashMap::new());
    };
    let mut custom = HashMap::new();
    let mut xfs = Vec::new();
    for node in doc.descendants().filter(|node| node.is_element()) {
        match node.tag_name().name() {
            "numFmt" => {
                if let (Some(id), Some(code)) =
                    (node.attribute("numFmtId"), node.attribute("formatCode"))
                {
                    if let Ok(id) = id.parse::<u32>() {
                        custom.insert(id, code.to_string());
                    }
                }
            }
            "cellXfs" => {
                for xf in node
                    .children()
                    .filter(|child| child.is_element() && child.tag_name().name() == "xf")
                {
                    xfs.push(
                        xf.attribute("numFmtId")
                            .and_then(|text| text.parse().ok())
                            .unwrap_or(0),
                    );
                }
            }
            _ => {}
        }
    }
    if xfs.is_empty() {
        xfs.push(0);
    }
    (xfs, custom)
}

#[derive(Clone, Debug)]
struct SharedStringItem {
    text: String,
    xml: String,
}

#[derive(Clone, Debug)]
struct SharedStrings {
    root: StartTag,
    items: Vec<SharedStringItem>,
}

fn parse_shared_strings(xml: &str) -> Result<SharedStrings> {
    let doc = roxmltree::Document::parse(xml)?;
    let root = doc.root_element();
    let raw = node_slice(xml, root);
    let end = find_tag_end(raw).ok_or_else(|| Error::msg("共享字符串表缺少起始标签。"))?;
    let items = root
        .children()
        .filter(|node| {
            node.has_tag_name("si") && node.tag_name().namespace() == root.tag_name().namespace()
        })
        .map(|node| SharedStringItem {
            text: shared_text(node),
            xml: node_slice(xml, node).to_string(),
        })
        .collect();
    Ok(SharedStrings {
        root: parse_start_tag(&raw[..=end]),
        items,
    })
}

#[derive(Default)]
struct OutputStrings {
    by_source: HashMap<usize, usize>,
    source_indices: Vec<usize>,
    count: usize,
}

impl OutputStrings {
    fn use_index(&mut self, index: usize) -> usize {
        self.count += 1;
        *self.by_source.entry(index).or_insert_with(|| {
            let new_index = self.source_indices.len();
            self.source_indices.push(index);
            new_index
        })
    }

    fn to_xml(&self, source: Option<&SharedStrings>) -> Result<Option<String>> {
        if self.source_indices.is_empty() {
            return Ok(None);
        }
        let source = source.ok_or_else(|| Error::msg("工作簿缺少引用的共享字符串表。"))?;
        // Keep root namespace declarations and exact rich-text runs, but only for retained cells.
        let mut root = source.root.clone();
        root.self_closing = false;
        set_attr(&mut root.attrs, "count", self.count.to_string());
        set_attr(
            &mut root.attrs,
            "uniqueCount",
            self.source_indices.len().to_string(),
        );
        let mut xml = render_start_tag(&root);
        for index in &self.source_indices {
            let entry = source
                .items
                .get(*index)
                .ok_or_else(|| Error::msg(format!("共享字符串索引 {index} 超出范围。")))?;
            xml.push_str(&entry.xml);
        }
        xml.push_str(&format!("</{}>", root.name));
        Ok(Some(xml))
    }
}

fn shared_text(node: Node) -> String {
    let mut out = String::new();
    collect_text(node, false, &mut out);
    out
}

fn collect_text(node: Node, in_phonetic: bool, out: &mut String) {
    for child in node.children() {
        if !child.is_element() {
            continue;
        }
        let name = child.tag_name().name();
        if name == "rPh" || in_phonetic {
            continue;
        }
        if name == "t" {
            for text in child.children().filter_map(|item| item.text()) {
                out.push_str(text);
            }
        } else {
            collect_text(child, false, out);
        }
    }
}

fn collect_direct_text(node: Node) -> String {
    let mut out = String::new();
    for child in node.children() {
        if let Some(text) = child.text() {
            out.push_str(text);
        }
    }
    out
}

fn strip_page_setup_rid(raw: &str) -> String {
    let (open, inner) = open_and_inner(raw);
    let mut tag = parse_start_tag(&open);
    tag.attrs.retain(|(name, _)| local_name(name) != "id");
    if inner.is_empty() && open.trim_end().ends_with("/>") {
        tag.self_closing = true;
        render_start_tag(&tag)
    } else {
        tag.self_closing = false;
        format!("{}{}</{}>", render_start_tag(&tag), inner, tag.name)
    }
}

fn parse_sheet(xml: &str, name: String, state: String, index: u32) -> Result<Sheet> {
    let doc = roxmltree::Document::parse(xml)?;
    let normalized = crate::xmlutil::unprefix_sheet(xml, doc.root_element());
    let (xml, doc) = if let Some(normalized) = normalized.as_deref() {
        drop(doc);
        (normalized, roxmltree::Document::parse(normalized)?)
    } else {
        (xml, doc)
    };
    let root = doc.root_element();
    let root_open = {
        let slice = node_slice(xml, root);
        let (open, _) = open_and_inner(slice);
        if open.is_empty() {
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                .to_string()
        } else {
            open
        }
    };
    let mut sheet = Sheet {
        name,
        state,
        index,
        root_open,
        cells: HashMap::new(),
        rows: BTreeMap::new(),
        cols_raw: None,
        cols: Vec::new(),
        merges: Vec::new(),
        array_ranges: Vec::new(),
        merge_slave_anchor: HashMap::new(),
        large_merges: Vec::new(),
        auto_filter: None,
        conditionals: Vec::new(),
        validations: Vec::new(),
        hyperlinks: Vec::new(),
        notes: Vec::new(),
        authors: Vec::new(),
        comments_open: "<comments>".into(),
        comment_list_open: "<commentList>".into(),
        vml: None,
        row_breaks: None,
        col_breaks: None,
        freeze: None,
        view_attrs: Vec::new(),
        sheet_pr: None,
        sheet_format: None,
        sheet_calc: None,
        protection: None,
        phonetic: None,
        print_options: None,
        page_margins: None,
        page_setup: None,
        header_footer: None,
        custom_properties: None,
        ignored_errors: None,
        ext_lst: None,
        has_drawing: false,
        unsupported: Vec::new(),
        max_row: 1,
        max_col: 1,
    };
    for child in root.children().filter(|node| node.is_element()) {
        let raw = node_slice(xml, child).to_string();
        match child.tag_name().name() {
            "dimension" => {}
            "sheetPr" => sheet.sheet_pr = Some(raw),
            "sheetFormatPr" => sheet.sheet_format = Some(raw),
            "sheetCalcPr" => sheet.sheet_calc = Some(raw),
            "sheetProtection" => sheet.protection = Some(raw),
            "phoneticPr" => sheet.phonetic = Some(raw),
            "printOptions" => sheet.print_options = Some(raw),
            "pageMargins" => sheet.page_margins = Some(raw),
            "pageSetup" => sheet.page_setup = Some(strip_page_setup_rid(&raw)),
            "headerFooter" => sheet.header_footer = Some(raw),
            "cols" => {
                sheet.cols = parse_cols(child);
                sheet.cols_raw = Some(raw);
            }
            "sheetData" => parse_rows(&mut sheet, child, xml)?,
            "mergeCells" => {
                for merge in child.children().filter(|node| node.is_element()) {
                    if let Some(refer) = merge.attribute("ref") {
                        if let Some(bounds) = range_bounds(refer) {
                            sheet.merges.push(bounds);
                        }
                    }
                }
            }
            "autoFilter" => sheet.auto_filter = Some(parse_auto_filter(child, xml)),
            "conditionalFormatting" => {
                let sqref = child.attribute("sqref").unwrap_or("").to_string();
                let rules = child
                    .children()
                    .filter(|node| node.is_element() && node.tag_name().name() == "cfRule")
                    .map(|node| node_slice(xml, node).to_string())
                    .collect();
                sheet.conditionals.push(CfBlock { sqref, rules });
            }
            "dataValidations" => {
                for item in child.children().filter(|node| node.is_element()) {
                    sheet.validations.push(node_slice(xml, item).to_string());
                }
            }
            "hyperlinks" => parse_hyperlinks(&mut sheet, child),
            "rowBreaks" => sheet.row_breaks = Some(parse_breaks(child, &raw, true)),
            "colBreaks" => sheet.col_breaks = Some(parse_breaks(child, &raw, false)),
            "sheetViews" => parse_views(&mut sheet, child),
            "customProperties" => sheet.custom_properties = Some(raw),
            "ignoredErrors" => sheet.ignored_errors = Some(raw),
            "drawing" => sheet.has_drawing = true,
            "picture" => push_unique(&mut sheet.unsupported, "图片"),
            "tableParts" => push_unique(&mut sheet.unsupported, "Excel 表对象"),
            "oleObjects" => push_unique(&mut sheet.unsupported, "嵌入对象"),
            "controls" => push_unique(&mut sheet.unsupported, "控件"),
            "extLst" => {
                if raw.contains("conditionalFormatting")
                    || raw.contains("dataValidations")
                    || raw.contains("sparkline")
                    || raw.contains("slicer")
                {
                    push_unique(&mut sheet.unsupported, "扩展的条件格式或数据验证");
                } else {
                    sheet.ext_lst = Some(raw);
                }
            }
            other if other.ends_with("pivotTables") || other.contains("pivot") => {
                push_unique(&mut sheet.unsupported, "数据透视表");
            }
            // Drop elements that cannot be safely emitted at the end of CT_Worksheet or carry
            // stale coordinates/relationships (legacyDrawing, legacyDrawingHF, drawingHF,
            // sortState, protectedRanges, scenarios, customSheetViews, cellWatches, etc.).
            _ => {}
        }
    }
    expand_shared(&mut sheet);
    const MAX_INDEXED_MERGE_CELLS: u64 = 100_000;
    for &(r1, c1, r2, c2) in &sheet.merges {
        let count = u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1);
        if count <= MAX_INDEXED_MERGE_CELLS {
            for r in r1..=r2 {
                for c in c1..=c2 {
                    if (r, c) != (r1, c1) {
                        sheet.merge_slave_anchor.insert((r, c), (r1, c1));
                    }
                }
            }
        } else {
            sheet.large_merges.push((r1, c1, r2, c2));
        }
    }
    let mut max_row = 0u32;
    let mut max_col = 0u32;
    for (row, col) in sheet.cells.keys() {
        max_row = max_row.max(*row);
        max_col = max_col.max(*col);
    }
    for (r1, c1, r2, c2) in &sheet.merges {
        max_row = max_row.max(*r2).max(*r1);
        max_col = max_col.max(*c2).max(*c1);
    }
    sheet.max_row = max_row.max(1);
    sheet.max_col = max_col.max(1);
    Ok(sheet)
}

fn push_unique(labels: &mut Vec<String>, label: &str) {
    if !labels.iter().any(|item| item == label) {
        labels.push(label.to_string());
    }
}

fn parse_cols(node: Node) -> Vec<ColSpan> {
    node.children()
        .filter(|child| child.is_element() && child.tag_name().name() == "col")
        .filter_map(|col| {
            let min = col.attribute("min")?.parse().ok()?;
            let max = col
                .attribute("max")
                .unwrap_or(col.attribute("min")?)
                .parse()
                .ok()?;
            let attrs = col
                .attributes()
                .filter(|item| item.name() != "min" && item.name() != "max")
                .map(|item| (qualified_attr(item), item.value().to_string()))
                .collect();
            Some(ColSpan { min, max, attrs })
        })
        .collect()
}

fn qualified_attr(attr: roxmltree::Attribute) -> String {
    attr.name().to_string()
}

fn parse_rows(sheet: &mut Sheet, node: Node, xml: &str) -> Result<()> {
    let mut last_row = 0u32;
    for row in node
        .children()
        .filter(|child| child.is_element() && child.tag_name().name() == "row")
    {
        let row_index = row
            .attribute("r")
            .and_then(|text| text.parse::<u32>().ok())
            .filter(|r| *r > 0)
            .unwrap_or(last_row + 1);
        last_row = row_index;
        let (open, _) = open_and_inner(node_slice(xml, row));
        sheet.rows.insert(row_index, open);
        let mut next_col = 1u32;
        for cell in row
            .children()
            .filter(|child| child.is_element() && child.tag_name().name() == "c")
        {
            let slice = node_slice(xml, cell);
            let (open, inner) = open_and_inner(slice);
            let reference = cell.attribute("r").unwrap_or("");
            let (col, row_from_ref) = if let Some(parsed) = parse_cell(&reference.replace('$', ""))
            {
                (column_index(&parsed.col).unwrap_or(next_col), parsed.row)
            } else {
                (next_col, row_index)
            };
            let cell_row = if row_from_ref > 0 {
                row_from_ref
            } else {
                row_index
            };
            last_row = last_row.max(cell_row);
            next_col = col + 1;
            let style = cell.attribute("s").and_then(|text| text.parse().ok());
            let (formula, payload) = parse_cell_parts(cell, cell.range().start + open.len())?;
            if matches!(formula, Some(FormulaKind::Array)) {
                let bounds = cell
                    .children()
                    .find(|n| n.has_tag_name("f"))
                    .and_then(|n| n.attribute("ref"))
                    .and_then(range_bounds);
                // An invalid/missing range cannot be proven disjoint from the output.
                sheet
                    .array_ranges
                    .push(bounds.unwrap_or((1, 1, 1_048_576, 16_384)));
            }
            sheet.cells.insert(
                (cell_row, col),
                Cell {
                    open,
                    inner,
                    formula,
                    payload,
                    style,
                },
            );
        }
    }
    Ok(())
}

fn parse_cell_parts(cell: Node, inner_start: usize) -> Result<(Option<FormulaKind>, CellPayload)> {
    let kind = cell.attribute("t").unwrap_or("");
    let mut formula = None;
    let mut value_text: Option<String> = None;
    let mut shared_index = None;
    let mut inline_text: Option<String> = None;
    for child in cell.children().filter(|node| node.is_element()) {
        match child.tag_name().name() {
            "f" => {
                let ftype = child.attribute("t");
                let text = collect_direct_text(child);
                formula = Some(match ftype {
                    Some("array") | Some("dataTable") => FormulaKind::Array,
                    Some("shared") => FormulaKind::Shared {
                        si: child
                            .attribute("si")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(0),
                        text: (!text.is_empty()).then_some(text),
                    },
                    _ => FormulaKind::Normal(text),
                });
            }
            "v" => {
                let text = collect_direct_text(child);
                if kind == "s" && !text.trim().is_empty() {
                    let index = text
                        .trim()
                        .parse::<usize>()
                        .map_err(|_| Error::msg(format!("无效的共享字符串索引：{text}。")))?;
                    let range = child.range();
                    shared_index = Some(CellPayload::SharedString {
                        index,
                        element: (range.start - inner_start)..(range.end - inner_start),
                    });
                }
                value_text = Some(text);
            }
            "is" => {
                inline_text = Some(shared_text(child));
            }
            _ => {}
        }
    }
    let payload = match kind {
        "b" => match value_text.as_deref() {
            Some(v) => CellPayload::Bool(v == "1" || v.eq_ignore_ascii_case("true")),
            None => CellPayload::Empty,
        },
        "e" => CellPayload::Error(value_text.unwrap_or_else(|| "#N/A".into())),
        "s" => shared_index.unwrap_or(CellPayload::Empty),
        "inlineStr" => inline_text
            .filter(|s| !s.is_empty())
            .map(CellPayload::InlineStr)
            .unwrap_or(CellPayload::Empty),
        "str" => value_text
            .filter(|s| !s.is_empty())
            .map(CellPayload::Str)
            .unwrap_or(CellPayload::Empty),
        "d" => value_text
            .filter(|s| !s.is_empty())
            .map(CellPayload::IsoDate)
            .unwrap_or(CellPayload::Empty),
        _ => value_text
            .filter(|s| !s.is_empty())
            .map(CellPayload::Number)
            .unwrap_or(CellPayload::Empty),
    };
    Ok((formula, payload))
}

fn expand_shared(sheet: &mut Sheet) {
    let mut masters: HashMap<u32, (u32, u32, String)> = HashMap::new();
    for ((row, col), cell) in &sheet.cells {
        if let Some(FormulaKind::Shared {
            si,
            text: Some(text),
        }) = &cell.formula
        {
            masters.insert(*si, (*row, *col, text.clone()));
        }
    }
    let coords: Vec<(u32, u32)> = sheet.cells.keys().copied().collect();
    for (row, col) in coords {
        let kind = sheet
            .cells
            .get(&(row, col))
            .and_then(|cell| cell.formula.clone());
        if let Some(FormulaKind::Shared { si, text }) = kind {
            let Some((master_row, master_col, master_text)) = masters
                .get(&si)
                .cloned()
                .or_else(|| text.map(|text| (row, col, text)))
            else {
                continue;
            };
            let origin = format!("{}{master_row}", column_letter(master_col));
            let dest = format!("{}{row}", column_letter(col));
            let expanded = match translate_formula(&format!("={master_text}"), &origin, &dest) {
                Ok(shifted) => FormulaKind::Normal(shifted.trim_start_matches('=').to_string()),
                Err(_) => FormulaKind::BrokenShared(master_text),
            };
            if let Some(cell) = sheet.cells.get_mut(&(row, col)) {
                cell.formula = Some(expanded);
            }
        }
    }
}

impl FilterValues {
    fn parse(column: Node) -> Option<Self> {
        let filters = column
            .children()
            .find(|node| node.has_tag_name("filters"))?;
        let base = column.range().start;
        let relative = |node: Node| node.range().start - base..node.range().end - base;
        let mut has_other_criteria = matches!(filters.attribute("blank"), Some("1" | "true"));
        let mut entries = Vec::new();
        for child in filters.children().filter(Node::is_element) {
            if child.has_tag_name("filter") {
                let value = child.attribute("val").unwrap_or("").trim().to_lowercase();
                entries.push((value, relative(child)));
            } else {
                has_other_criteria = true;
            }
        }
        (!entries.is_empty()).then(|| Self {
            span: relative(filters),
            entries,
            has_other_criteria,
        })
    }

    fn retain_present(&self, raw: &str, present: &BTreeSet<String>) -> String {
        let mut result = String::with_capacity(raw.len());
        let mut start = 0;
        let mut any = self.has_other_criteria;
        for (value, range) in &self.entries {
            if present.contains(value) {
                any = true;
            } else {
                result.push_str(&raw[start..range.start]);
                start = range.end;
            }
        }
        if !any {
            // A list with no matching values would hide every retained row.
            result.clear();
            result.push_str(&raw[..self.span.start]);
            start = self.span.end;
        }
        result.push_str(&raw[start..]);
        result
    }
}

fn parse_auto_filter(node: Node, xml: &str) -> AutoFilter {
    let mut columns = Vec::new();
    let mut sort_xml = None;
    for child in node.children().filter(|child| child.is_element()) {
        match child.tag_name().name() {
            "filterColumn" => columns.push(FilterCol {
                values: FilterValues::parse(child),
                col_id: child
                    .attribute("colId")
                    .and_then(|text| text.parse().ok())
                    .unwrap_or(0),
                raw: node_slice(xml, child).to_string(),
            }),
            "sortState" => sort_xml = Some(node_slice(xml, child).to_string()),
            _ => {}
        }
    }
    AutoFilter {
        refer: node.attribute("ref").unwrap_or("").to_string(),
        columns,
        sort_xml,
    }
}

fn parse_hyperlinks(sheet: &mut Sheet, node: Node) {
    for link in node.children().filter(|child| child.is_element()) {
        let Some(refer) = link.attribute("ref") else {
            continue;
        };
        let Some((r1, c1, _, _)) = range_bounds(refer) else {
            continue;
        };
        sheet.hyperlinks.push(Hyperlink {
            row: r1,
            col: c1,
            location: link.attribute("location").map(str::to_string),
            target: None,
            tooltip: link.attribute("tooltip").map(str::to_string),
            display: link.attribute("display").map(str::to_string),
            // The relationship id is resolved once sheet rels are known.
        });
        if let Some(id) = link
            .attributes()
            .find(|item| item.name() == "id")
            .map(|item| item.value().to_string())
        {
            sheet.hyperlinks.last_mut().unwrap().target = Some(id);
        }
    }
}

fn parse_breaks(node: Node, raw: &str, rows: bool) -> PageBreaks {
    let items = node
        .children()
        .filter(|child| child.is_element() && child.tag_name().name() == "brk")
        .filter_map(|child| {
            let id = child.attribute("id")?.parse().ok()?;
            let attrs = child
                .attributes()
                .map(|item| (item.name().to_string(), item.value().to_string()))
                .collect();
            Some((id, attrs))
        })
        .collect();
    PageBreaks {
        raw: raw.to_string(),
        items,
        rows,
    }
}

fn parse_views(sheet: &mut Sheet, node: Node) {
    let Some(view) = node
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "sheetView")
    else {
        return;
    };
    sheet.view_attrs = view
        .attributes()
        .map(|item| (item.name().to_string(), item.value().to_string()))
        .collect();
    if let Some(pane) = view
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "pane")
    {
        if matches!(
            pane.attribute("state"),
            Some("frozen") | Some("frozenSplit")
        ) {
            let x_split = pane
                .attribute("xSplit")
                .and_then(|v| v.parse::<f64>().ok())
                .map(|v| v.max(0.0).round() as u32);
            let y_split = pane
                .attribute("ySplit")
                .and_then(|v| v.parse::<f64>().ok())
                .map(|v| v.max(0.0).round() as u32);
            if x_split.is_some() || y_split.is_some() {
                let col = x_split.unwrap_or(0) + 1;
                let row = y_split.unwrap_or(0) + 1;
                if row > 1 || col > 1 {
                    sheet.freeze = Some((row, col));
                }
            } else if let Some(cell) = pane.attribute("topLeftCell") {
                if let Some(parsed) = parse_cell(&cell.replace('$', "")) {
                    if let Some(col) = column_index(&parsed.col) {
                        if parsed.row > 1 || col > 1 {
                            sheet.freeze = Some((parsed.row, col));
                        }
                    }
                }
            }
        }
    }
}

fn attach_sheet_parts(
    sheet: &mut Sheet,
    sheet_path: &str,
    rels: &[Rel],
    parts: &HashMap<String, Vec<u8>>,
) {
    // Hyperlink relationship ids were stashed in `target` temporarily.
    for link in &mut sheet.hyperlinks {
        if let Some(id) = link.target.clone() {
            if let Some(rel) = rels
                .iter()
                .find(|rel| rel.id == id && rel.kind == NS_REL_HYPER)
            {
                link.target = Some(rel.target.clone());
            } else if rels.iter().any(|rel| rel.id == id) {
                link.target = rels
                    .iter()
                    .find(|rel| rel.id == id)
                    .map(|rel| rel.target.clone());
            } else {
                link.target = None;
            }
        }
    }
    if let Some(rel) = rels.iter().find(|rel| rel.kind == NS_REL_COMMENTS) {
        let path = resolve_target(sheet_path, &rel.target);
        if let Some(bytes) = parts.get(&path) {
            if let Ok(xml) = to_text(bytes) {
                parse_comments(sheet, &xml);
            }
        }
    }
    if let Some(rel) = rels.iter().find(|rel| rel.kind == NS_REL_VML) {
        let path = resolve_target(sheet_path, &rel.target);
        if let Some(bytes) = parts.get(&path) {
            if let Ok(xml) = to_text(bytes) {
                sheet.vml = Some(xml);
            }
        }
    }
    let mut drawing_classified = false;
    for rel in rels {
        if rel.kind.ends_with("/chart") {
            push_unique(&mut sheet.unsupported, "图表");
            drawing_classified = true;
        }
        if rel.kind.ends_with("/image") {
            push_unique(&mut sheet.unsupported, "图片");
            drawing_classified = true;
        }
        if rel.kind.ends_with("/drawing") {
            let path = resolve_target(sheet_path, &rel.target);
            if let Some(bytes) = parts.get(&path) {
                if let Ok(xml) = to_text(bytes) {
                    let lower = xml.to_ascii_lowercase();
                    if lower.contains("chart") {
                        push_unique(&mut sheet.unsupported, "图表");
                        drawing_classified = true;
                    }
                    if lower.contains("blip") || lower.contains(":pic") || lower.contains("<pic") {
                        push_unique(&mut sheet.unsupported, "图片");
                        drawing_classified = true;
                    }
                }
            }
            let drawing_rels_path = rels_for(&path);
            if let Some(bytes) = parts.get(&drawing_rels_path) {
                if let Ok(xml) = to_text(bytes) {
                    for drel in parse_rels(&xml) {
                        if drel.kind.ends_with("/chart") {
                            push_unique(&mut sheet.unsupported, "图表");
                            drawing_classified = true;
                        }
                        if drel.kind.ends_with("/image") {
                            push_unique(&mut sheet.unsupported, "图片");
                            drawing_classified = true;
                        }
                    }
                }
            }
        }
        if rel.kind.contains("pivotTable") {
            push_unique(&mut sheet.unsupported, "数据透视表");
        }
        if rel.kind.contains("/table") {
            push_unique(&mut sheet.unsupported, "Excel 表对象");
        }
        if rel.kind.contains("threadedComment") {
            push_unique(&mut sheet.unsupported, "线程批注");
        }
    }
    if sheet.has_drawing && !drawing_classified {
        push_unique(&mut sheet.unsupported, "图片");
    }
}

fn parse_comments(sheet: &mut Sheet, xml: &str) {
    let Ok(doc) = roxmltree::Document::parse(xml) else {
        return;
    };
    // Retained comments can use e.g. xr:uid inherited from either parent.
    let root = doc.root_element();
    sheet.comments_open = open_and_inner(node_slice(xml, root)).0;
    if let Some(list) = root
        .children()
        .find(|node| node.has_tag_name("commentList"))
    {
        let mut tag = parse_start_tag(&open_and_inner(node_slice(xml, list)).0);
        tag.name = "commentList".into();
        tag.self_closing = false;
        sheet.comment_list_open = render_start_tag(&tag);
    }
    for author in doc
        .descendants()
        .filter(|node| node.is_element() && node.tag_name().name() == "author")
    {
        sheet.authors.push(author.text().unwrap_or("").to_string());
    }
    for comment in doc
        .descendants()
        .filter(|node| node.is_element() && node.tag_name().name() == "comment")
    {
        let Some(refer) = comment.attribute("ref") else {
            continue;
        };
        let Some((row, col, _, _)) = range_bounds(refer) else {
            continue;
        };
        sheet.notes.push(Note {
            row,
            col,
            raw: node_slice(xml, comment).to_string(),
        });
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::dates::ExcelValue;

    fn sample_book() -> Book {
        let styles = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>
  <fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><name val="宋体"/><color rgb="FF112233"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="164" fontId="1" fillId="0" borderId="0"/></cellXfs>
</styleSheet>"#;
        let sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:B5"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>
  <cols><col min="2" max="2" width="26" customWidth="1"/></cols>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>部门</t></is></c><c r="B1" t="inlineStr"><is><t>金额</t></is></c></row>
    <row r="2" ht="22" customHeight="1"><c r="A2" t="inlineStr"><is><t>财务科</t></is></c><c r="B2" s="1"><v>46290</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>预算科</t></is></c><c r="B3"><v>20</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>财务科</t></is></c><c r="B4"><f>B2+B3</f></c></row>
    <row r="5"><c r="A5" t="inlineStr"><is><t>合计</t></is></c><c r="B5"><f>SUM(B2:B4)</f></c></row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A3:A3"/></mergeCells>
</worksheet>"#;
        let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="分配" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
        let files = vec![
            ("[Content_Types].xml".into(), b"<Types/>".to_vec()),
            ("_rels/.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_OFFICE_DOC}\" Target=\"xl/workbook.xml\"/></Relationships>").into_bytes()),
            ("xl/workbook.xml".into(), workbook.into()),
            ("xl/_rels/workbook.xml.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{NS_REL_STYLES}\" Target=\"styles.xml\"/></Relationships>").into_bytes()),
            ("xl/styles.xml".into(), styles.into()),
            ("xl/worksheets/sheet1.xml".into(), sheet.into()),
        ];
        load_bytes(&zip_store(&files).unwrap()).unwrap()
    }

    fn assert_valid_ooxml(bytes: &[u8]) {
        let parts = unzip(bytes).expect("valid zip");
        assert!(parts.contains_key("[Content_Types].xml"));
        assert!(parts.contains_key("_rels/.rels"));
        assert!(parts.contains_key("xl/workbook.xml"));
        assert!(parts.contains_key("xl/_rels/workbook.xml.rels"));
        assert!(parts.contains_key("xl/styles.xml"));

        // 1. All XML and .rels parts must be well-formed with bound namespaces.
        for (name, data) in &parts {
            if name.ends_with(".xml") || name.ends_with(".rels") {
                let text = to_text(data).unwrap_or_else(|e| panic!("{name} utf-8 error: {e}"));
                roxmltree::Document::parse(&text)
                    .unwrap_or_else(|e| panic!("{name} invalid XML: {e}\n{text}"));
            }
        }

        // 2. Content types overrides must point to existing parts.
        let ct_xml = to_text(&parts["[Content_Types].xml"]).unwrap();
        let ct_doc = roxmltree::Document::parse(&ct_xml).unwrap();
        for node in ct_doc
            .descendants()
            .filter(|n| n.is_element() && n.tag_name().name() == "Override")
        {
            let part = node.attribute("PartName").unwrap().trim_start_matches('/');
            assert!(
                parts.contains_key(part),
                "Content_Types Override points to missing part: {part}"
            );
        }

        // 3. All .rels files must have unique IDs and valid internal targets.
        let mut rels_by_owner: HashMap<String, HashMap<String, String>> = HashMap::new();
        for (name, data) in &parts {
            if !name.ends_with(".rels") {
                continue;
            }
            let text = to_text(data).unwrap();
            let doc = roxmltree::Document::parse(&text).unwrap();
            let base = if name == "_rels/.rels" {
                String::new()
            } else {
                let stripped = name.strip_suffix(".rels").unwrap();
                stripped.replace("/_rels/", "/")
            };
            let mut ids = HashMap::new();
            for rel in doc
                .descendants()
                .filter(|n| n.is_element() && n.tag_name().name() == "Relationship")
            {
                let id = rel.attribute("Id").unwrap().to_string();
                let target = rel.attribute("Target").unwrap().to_string();
                let external = rel.attribute("TargetMode") == Some("External");
                assert!(
                    ids.insert(id.clone(), target.clone()).is_none(),
                    "duplicate rel Id {id} in {name}"
                );
                if !external {
                    let resolved = if base.is_empty() {
                        target.trim_start_matches('/').to_string()
                    } else {
                        resolve_target(&base, &target)
                    };
                    assert!(
                        parts.contains_key(&resolved),
                        "dangling relationship in {name}: Id={id} Target={target} -> {resolved}"
                    );
                }
            }
            rels_by_owner.insert(base, ids);
        }

        // 4. CT_Workbook child order, sheet r:ids, and special definedNames.
        const WB_ORDER: &[&str] = &[
            "fileVersion",
            "fileSharing",
            "workbookPr",
            "workbookProtection",
            "bookViews",
            "sheets",
            "functionGroups",
            "externalReferences",
            "definedNames",
            "calcPr",
            "extLst",
        ];
        let wb_xml = to_text(&parts["xl/workbook.xml"]).unwrap();
        let wb_doc = roxmltree::Document::parse(&wb_xml).unwrap();
        let wb_rels = rels_by_owner.get("xl/workbook.xml").expect("workbook rels");
        let mut last_idx: Option<usize> = None;
        for child in wb_doc.root_element().children().filter(|n| n.is_element()) {
            let tag = child.tag_name().name();
            let pos = WB_ORDER
                .iter()
                .position(|&name| name == tag)
                .unwrap_or_else(|| panic!("unexpected workbook child <{tag}>"));
            if let Some(prev) = last_idx {
                assert!(
                    pos > prev,
                    "workbook child <{tag}> out of XSD order (after {})",
                    WB_ORDER[prev]
                );
            }
            last_idx = Some(pos);
            if tag == "sheets" {
                for s in child.children().filter(|n| n.is_element()) {
                    let rid = s.attributes().find(|a| a.name() == "id").unwrap().value();
                    assert!(
                        wb_rels.contains_key(rid),
                        "sheet r:id={rid} missing from workbook.xml.rels"
                    );
                }
            }
            if tag == "definedNames" {
                for dn in child.children().filter(|n| n.is_element()) {
                    let name = dn.attribute("name").unwrap_or("");
                    let body = dn.text().unwrap_or("");
                    if name.starts_with("_xlnm.") {
                        assert!(
                            !body.contains("#REF!"),
                            "special definedName {name} contains #REF!: {body}"
                        );
                    }
                }
            }
        }

        // 5. CT_Worksheet child order, single <dimension>, no dangling r:id / cm / vm / invalid panes / #REF! sort.
        const WS_ORDER: &[&str] = &[
            "sheetPr",
            "dimension",
            "sheetViews",
            "sheetFormatPr",
            "cols",
            "sheetData",
            "sheetCalcPr",
            "sheetProtection",
            "autoFilter",
            "mergeCells",
            "phoneticPr",
            "conditionalFormatting",
            "dataValidations",
            "hyperlinks",
            "printOptions",
            "pageMargins",
            "pageSetup",
            "headerFooter",
            "rowBreaks",
            "colBreaks",
            "customProperties",
            "ignoredErrors",
            "legacyDrawing",
            "extLst",
        ];
        let mut seen_code_names = BTreeSet::new();
        for (name, data) in &parts {
            if !name.starts_with("xl/worksheets/sheet") || !name.ends_with(".xml") {
                continue;
            }
            let ws_xml = to_text(data).unwrap();
            let ws_doc = roxmltree::Document::parse(&ws_xml).unwrap();
            let sheet_rels = rels_by_owner.get(name);
            let mut dim_count = 0usize;
            let mut last_idx: Option<usize> = None;
            for child in ws_doc.root_element().children().filter(|n| n.is_element()) {
                let tag = child.tag_name().name();
                if tag == "dimension" {
                    dim_count += 1;
                }
                let pos = WS_ORDER
                    .iter()
                    .position(|&expected| expected == tag)
                    .unwrap_or_else(|| panic!("{name}: unexpected worksheet child <{tag}>"));
                if let Some(prev) = last_idx {
                    if tag == "conditionalFormatting" {
                        assert!(pos >= prev, "{name}: <{tag}> out of XSD order");
                    } else {
                        assert!(
                            pos > prev,
                            "{name}: <{tag}> out of XSD order (after {})",
                            WS_ORDER[prev]
                        );
                    }
                }
                last_idx = Some(pos);
                if tag == "sheetPr" {
                    if let Some(cn) = child.attribute("codeName") {
                        assert!(
                            seen_code_names.insert(cn.to_string()),
                            "duplicate codeName {cn}"
                        );
                    }
                }
                if tag == "pageSetup" {
                    assert!(
                        child.attributes().all(|a| a.name() != "id"),
                        "{name}: pageSetup still has r:id"
                    );
                }
                if tag == "cols" {
                    let mut prev_max = 0u32;
                    for col in child
                        .children()
                        .filter(|n| n.is_element() && n.tag_name().name() == "col")
                    {
                        let min: u32 = col.attribute("min").unwrap().parse().unwrap();
                        let max: u32 = col.attribute("max").unwrap().parse().unwrap();
                        assert!(
                            min >= 1 && max >= min && max <= 16384 && min > prev_max,
                            "{name}: invalid col span {min}..={max}"
                        );
                        prev_max = max;
                    }
                }
            }
            assert_eq!(
                dim_count, 1,
                "{name}: expected exactly 1 <dimension>, got {dim_count}"
            );
            for node in ws_doc.descendants().filter(|n| n.is_element()) {
                let tag = node.tag_name().name();
                if tag == "c" {
                    assert!(node.attribute("cm").is_none(), "{name}: <c> still has cm");
                    assert!(node.attribute("vm").is_none(), "{name}: <c> still has vm");
                }
                if tag == "pane" {
                    let xs = node.attribute("xSplit").unwrap_or("0");
                    let ys = node.attribute("ySplit").unwrap_or("0");
                    assert!(
                        !(xs == "0" && ys == "0"),
                        "{name}: invalid zero-split <pane>"
                    );
                }
                if tag == "sortState" || tag == "sortCondition" {
                    if let Some(r) = node.attribute("ref") {
                        assert!(
                            !r.contains("#REF!"),
                            "{name}: <{tag}> ref contains #REF!: {r}"
                        );
                    }
                }
                for attr in node.attributes() {
                    if attr.namespace()
                        == Some(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                        )
                        && attr.name() == "id"
                    {
                        let rid = attr.value();
                        assert!(
                            sheet_rels.is_some_and(|m| m.contains_key(rid)),
                            "{name}: dangling r:id={rid} on <{tag}>"
                        );
                    }
                }
            }
        }
    }

    #[test]
    fn shared_strings_are_scoped_to_each_output_and_keep_rich_text() {
        let mut book = sample_book();
        let table = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="99" uniqueCount="99">
            <si><t>Only on another sheet</t></si><si><t>Only in group B</t></si>
            <si><r><rPr><b/></rPr><t xml:space="preserve"> Rich </t></r><r><t>A</t></r></si>
            <si><t>Header</t></si><si><t>Only in group C</t></si></sst>"#;
        book.shared_strings = Some(parse_shared_strings(table).unwrap());
        let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
            <row r="1"><c r="A1" t="s"><v>3</v></c></row>
            <row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>2</v></c></row>
            <row r="3"><c r="A3" t="s"><v>1</v></c></row>
            <row r="4"><c r="A4" t="s"><v>4</v></c></row>
            <row r="5"><c r="A5"><v>42</v></c></row>
            </sheetData></worksheet>"#;
        let sheet = parse_sheet(sheet_xml, "Data".into(), "visible".into(), 0).unwrap();
        let (one, _) = build_one_file(&book, &sheet, &[2], 1, 0, false, "A").unwrap();
        let (combined, _, _) = build_combined_file(
            &book,
            &sheet,
            &[("A".into(), vec![2]), ("B".into(), vec![3])],
            1,
            0,
            false,
            "A and B",
            None,
        )
        .unwrap();
        for (bytes, count, unique, include_b) in
            [(&one, "3", "2", false), (&combined, "5", "3", true)]
        {
            assert_valid_ooxml(bytes);
            let parts = unzip(bytes).unwrap();
            let xml = std::str::from_utf8(&parts["xl/sharedStrings.xml"]).unwrap();
            let table = roxmltree::Document::parse(xml).unwrap();
            assert_eq!(table.root_element().attribute("count"), Some(count));
            assert_eq!(table.root_element().attribute("uniqueCount"), Some(unique));
            assert!(!xml.contains("Only on another sheet"));
            assert!(!xml.contains("Only in group C"));
            assert_eq!(xml.contains("Only in group B"), include_b);
            assert!(xml.contains(r#"<rPr><b/></rPr><t xml:space="preserve"> Rich </t>"#));
            let result = load_bytes(bytes).unwrap();
            let first = result.sheet(None).unwrap();
            for (row, column, expected) in [(1, 1, "Header"), (2, 1, " Rich A"), (2, 2, " Rich A")]
            {
                assert_eq!(
                    result.cell_value(first, row, column),
                    ExcelValue::Text(expected.into())
                );
            }
            if include_b {
                let second = result.sheet(Some("B")).unwrap();
                assert_eq!(
                    result.cell_value(second, 1, 1),
                    ExcelValue::Text("Header".into())
                );
                assert_eq!(
                    result.cell_value(second, 2, 1),
                    ExcelValue::Text("Only in group B".into())
                );
            }
        }
        let (numeric, _) = build_one_file(&book, &sheet, &[5], 0, 0, false, "numeric").unwrap();
        assert_valid_ooxml(&numeric);
        let numeric_parts = unzip(&numeric).unwrap();
        assert!(!numeric_parts.contains_key("xl/sharedStrings.xml"));
        assert_eq!(load_bytes(&numeric).unwrap().sheets.len(), 1);
    }

    #[test]
    fn array_cache_is_rejected_only_where_the_range_intersects() {
        let book = sample_book();
        for kind in ["array", "dataTable"] {
            let xml = format!(
                r#"<worksheet><sheetData>
                <row r="1"><c r="A1"><v>1</v></c></row>
                <row r="2"><c r="B2"><f t="{kind}" ref="B2:C3">D2:E3</f><v>10</v></c></row>
                <row r="3"><c r="C3"><v>99</v></c></row>
                <row r="4"><c r="D4"><v>2</v></c></row>
            </sheetData></worksheet>"#
            );
            let sheet = parse_sheet(&xml, "S".into(), "visible".into(), 0).unwrap();
            for by_columns in [true, false] {
                assert!(sheet.check_array_keys(3, 4, 3, by_columns).is_err());
                assert!(sheet.check_array_keys(3, 4, 1, by_columns).is_ok());
                let err =
                    build_one_file(&book, &sheet, &[3], 1, 0, by_columns, "out.xlsx").unwrap_err();
                assert!(err.to_string().contains("B2:C3"));
                let (out, _) =
                    build_one_file(&book, &sheet, &[4], 1, 0, by_columns, "out.xlsx").unwrap();
                assert_valid_ooxml(&out);
            }
        }
    }

    #[test]
    fn disconnected_rules_shift_from_first_area_in_both_directions() {
        for (by_columns, refs, formula, mapped, expected) in [
            (false, "C2 C4", "$B2&gt;0", "C3", "$B3&gt;0"),
            (true, "B3 D3", "B$2&gt;0", "C3", "C$2&gt;0"),
        ] {
            for kept in [&[1, 2, 4][..], &[1, 3, 4][..]] {
                let mut mapper = Mapper::new(kept, by_columns, "S", "S");
                let cf = CfBlock {
                    sqref: refs.into(),
                    rules: vec![format!("<cfRule><formula>{formula}</formula></cfRule>")],
                };
                let rendered = render_conditionals(&[cf], &mut mapper).unwrap();
                assert!(rendered.contains(&format!(
                    r#"sqref="{mapped}"><cfRule><formula>{expected}</formula>"#
                )));
                let dv = format!(
                    r#"<dataValidation sqref="{refs}"><formula1>{formula}</formula1><formula2>{formula}</formula2></dataValidation>"#
                );
                let rendered = render_validations(&[dv], &mut mapper).unwrap().unwrap();
                assert!(rendered.contains(&format!(r#"sqref="{mapped}"><formula1>{expected}</formula1><formula2>{expected}</formula2>"#)));
            }
        }
    }

    #[test]
    fn list_filters_remove_absent_items_without_dropping_other_criteria() {
        for (extra, keep_list) in [("", false), (r#" blank="1""#, true)] {
            let raw = format!(
                r#"<filterColumn colId="2"><filters{extra}><filter val="甲"/><filter val="乙"/></filters></filterColumn>"#
            );
            let doc = roxmltree::Document::parse(&raw).unwrap();
            let values = FilterValues::parse(doc.root_element()).unwrap();
            let one = values.retain_present(&raw, &BTreeSet::from(["乙".into()]));
            assert!(!one.contains('甲') && one.contains('乙'));
            let none = values.retain_present(&raw, &BTreeSet::new());
            assert!(!none.contains('甲') && !none.contains('乙'));
            assert_eq!(none.contains("<filters"), keep_list);
            roxmltree::Document::parse(&none).unwrap();
        }
    }

    #[test]
    fn split_keeps_style_index_and_rewrites_formula() {
        let book = sample_book();
        let sheet = book.sheet(None).unwrap();
        assert_eq!(
            book.cell_value(sheet, 2, 1).group_text().as_deref(),
            Some("财务科")
        );
        match book.cell_value(sheet, 2, 2) {
            ExcelValue::Date(date) => assert_eq!((date.year, date.month, date.day), (2026, 9, 25)),
            other => panic!("expected a date, got {other:?}"),
        }
        let (bytes, _) = build_one_file(&book, sheet, &[2, 4], 1, 1, false, "out.xlsx").unwrap();
        assert_valid_ooxml(&bytes);
        let out = load_bytes(&bytes).unwrap();
        let out_sheet = out.sheet(Some("分配")).unwrap();
        assert_eq!(
            out.cell_value(out_sheet, 2, 1).group_text().as_deref(),
            Some("财务科")
        );
        assert_eq!(
            out.cell_value(out_sheet, 3, 1).group_text().as_deref(),
            Some("财务科")
        );
        assert!(
            matches!(out.cell_value(out_sheet, 3, 2), ExcelValue::Formula(text) if text.contains("B2"))
        );
        assert!(
            matches!(out.cell_value(out_sheet, 4, 2), ExcelValue::Formula(text) if text.contains("B2:B3"))
        );
        let cell = out_sheet.cells.get(&(2, 2)).unwrap();
        assert_eq!(cell.style, Some(1));
        assert!(out_sheet.rows.get(&2).unwrap().contains("ht=\"22\""));
        assert!(out_sheet
            .cols_raw
            .as_ref()
            .unwrap()
            .contains("width=\"26\""));
        assert!(String::from_utf8(out.styles_xml.clone())
            .unwrap()
            .contains("宋体"));
    }

    #[test]
    fn regression_c1_c2_c3_rich_text_namespaces_metadata_and_dangling_rels() {
        let styles = minimal_styles();
        // Rich inlineStr with <family val="2"/> and <rPh> phonetic run, static t="str" with <v>,
        // t="d" ISO date, cm/vm attrs, pageSetup r:id, legacyDrawingHF, unknown element, comment without VML.
        let sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr codeName="Sheet1"/>
  <dimension ref="A1:D3"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A50" state="frozen"/></sheetView></sheetViews>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><r><rPr><family val="2"/></rPr><t>部门</t></r><rPh sb="0" eb="1"><t>bu</t></rPh></is></c><c r="B1" t="str"><v>静态文本</v></c><c r="C1" t="d"><v>2026-09-25T00:00:00Z</v></c><c r="D1" cm="1" vm="2"><v>42</v></c></row>
    <row><c r="A2" t="inlineStr"><is><r><rPr><family val="2"/></rPr><t>甲</t></r></is></c><c r="B2" t="str"><v>内容A</v></c><c r="C2" t="d"><v>2026-09-25T08:30:00</v></c><c r="D2"><f>D1+1</f></c></row>
    <row><c r="A3" t="inlineStr"><is><t>乙</t></is></c><c r="B3"><v>99</v></c></row>
  </sheetData>
  <pageSetup orientation="landscape" r:id="rIdPrinter"/>
  <legacyDrawingHF r:id="rIdHF"/>
</worksheet>"#;
        let comments = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>A</author></authors><commentList><comment ref="A2" authorId="0"><text><t>note</t></text></comment></commentList></comments>"#;
        let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x15" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">
  <fileVersion appName="xl"/>
  <fileSharing userName="u"/>
  <workbookPr defaultThemeVersion="166925"/>
  <workbookProtection lockStructure="1"/>
  <sheets><sheet name="数据" sheetId="1" r:id="rId1"/></sheets>
  <extLst><ext uri="{000}"><x15:workbookPr/></ext></extLst>
</workbook>"#;
        let sheet_rels = format!(
            "<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rIdC\" Type=\"{NS_REL_COMMENTS}\" Target=\"../comments/comment1.xml\"/></Relationships>"
        );
        let files = vec![
            ("[Content_Types].xml".into(), b"<Types/>".to_vec()),
            ("_rels/.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_OFFICE_DOC}\" Target=\"xl/workbook.xml\"/></Relationships>").into_bytes()),
            ("xl/workbook.xml".into(), workbook.into()),
            ("xl/_rels/workbook.xml.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{NS_REL_STYLES}\" Target=\"styles.xml\"/></Relationships>").into_bytes()),
            ("xl/styles.xml".into(), styles.into()),
            ("xl/worksheets/sheet1.xml".into(), sheet.into()),
            ("xl/worksheets/_rels/sheet1.xml.rels".into(), sheet_rels.into()),
            ("xl/comments/comment1.xml".into(), comments.into()),
        ];
        let book = load_bytes(&zip_store(&files).unwrap()).unwrap();
        let s = book.sheet(None).unwrap();
        // C2: inlineStr with <family val="2"/> must NOT be misparsed as formula, and <rPh> skipped
        assert_eq!(
            book.cell_value(s, 1, 1).group_text().as_deref(),
            Some("部门")
        );
        assert_eq!(book.cell_value(s, 2, 1).group_text().as_deref(), Some("甲"));
        // C2: static t="str" reads <v>
        assert_eq!(
            book.cell_value(s, 1, 2).group_text().as_deref(),
            Some("静态文本")
        );
        assert_eq!(
            book.cell_value(s, 2, 2).group_text().as_deref(),
            Some("内容A")
        );
        // H6: t="d" ISO-8601 normalized
        assert_eq!(
            book.cell_value(s, 1, 3).group_text().as_deref(),
            Some("2026-09-25")
        );
        assert_eq!(
            book.cell_value(s, 2, 3).group_text().as_deref(),
            Some("2026-09-25 08:30:00")
        );
        // H5: scrolled frozen pane uses ySplit=1 -> freeze row 2, NOT row 50
        assert_eq!(s.freeze, Some((2, 1)));
        // Build combined workbook (tests duplicate codeName stripping, namespaces, fileSharing order, no core.xml, no VML)
        let (bytes, _, _) = build_combined_file(
            &book,
            s,
            &[("甲".into(), vec![2]), ("乙".into(), vec![3])],
            1,
            0,
            false,
            "combined.xlsx",
            None,
        )
        .unwrap();
        assert_valid_ooxml(&bytes);
        let out = load_bytes(&bytes).unwrap();
        let s1 = out.sheet(Some("甲")).unwrap();
        assert_eq!(out.cell_value(s1, 2, 1).group_text().as_deref(), Some("甲"));
        assert_eq!(s1.freeze, Some((2, 1)));
    }

    #[test]
    fn regression_h2_h3_h4_h5_vml_merges_print_area_sort_state_and_zero_freeze() {
        let styles = minimal_styles();
        let sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:C5"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>组</t></is></c><c r="B1" t="inlineStr"><is><t>值</t></is></c><c r="C1" t="inlineStr"><is><t>合并</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>甲</t></is></c><c r="B2"><v>10</v></c><c r="C2" s="0"><f>B5</f></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>甲</t></is></c><c r="B3"><v>20</v></c><c r="C3" s="0"/></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>乙</t></is></c><c r="B4"><v>30</v></c></row>
    <row r="5"><c r="A5" t="inlineStr"><is><t>乙</t></is></c><c r="B5"><v>40</v></c></row>
  </sheetData>
  <autoFilter ref="A1:C5"><sortState ref="A2:C5"><sortCondition ref="B2:B3"/><sortCondition ref="B4:B5"/></sortState></autoFilter>
  <mergeCells count="1"><mergeCell ref="C2:C3"/></mergeCells>
</worksheet>"#;
        let comments = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>U</author></authors><commentList>
  <comment ref="A2" authorId="0"><text><t>first</t></text></comment>
  <comment ref="A5" authorId="0"><text><t>second</t></text></comment>
</commentList></comments>"#;
        let vml = r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
  <v:shape id="s1" style="background:red"><x:ClientData ObjectType="Note"><x:Anchor>1, 0, 1, 0, 3, 0, 4, 0</x:Anchor><x:Row>1</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>
  <v:shape id="s2" style="background:blue"><x:ClientData ObjectType="Note"><x:Anchor>1, 0, 4, 0, 3, 0, 7, 0</x:Anchor><x:Row>4</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>
</xml>"#;
        let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>
  <definedNames>
    <definedName name="_xlnm.Print_Area" localSheetId="0">S!$A$1:$C$3,S!$A$4:$C$5</definedName>
  </definedNames>
</workbook>"#;
        let sheet_rels = format!(
            "<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rIdC\" Type=\"{NS_REL_COMMENTS}\" Target=\"../comments/comment1.xml\"/><Relationship Id=\"rIdV\" Type=\"{NS_REL_VML}\" Target=\"../drawings/vmlDrawing1.vml\"/></Relationships>"
        );
        let files = vec![
            ("[Content_Types].xml".into(), b"<Types/>".to_vec()),
            ("_rels/.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_OFFICE_DOC}\" Target=\"xl/workbook.xml\"/></Relationships>").into_bytes()),
            ("xl/workbook.xml".into(), workbook.into()),
            ("xl/_rels/workbook.xml.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{NS_REL_STYLES}\" Target=\"styles.xml\"/></Relationships>").into_bytes()),
            ("xl/styles.xml".into(), styles.into()),
            ("xl/worksheets/sheet1.xml".into(), sheet.into()),
            ("xl/worksheets/_rels/sheet1.xml.rels".into(), sheet_rels.into()),
            ("xl/comments/comment1.xml".into(), comments.into()),
            ("xl/drawings/vmlDrawing1.vml".into(), vml.into()),
        ];
        let book = load_bytes(&zip_store(&files).unwrap()).unwrap();
        let s = book.sheet(None).unwrap();

        // Group "甲" keeps header 1 + rows 2, 3:
        // H3: C2 anchor (=B5 -> #REF!) must be counted ONCE, and C3 slave keeps s="0".
        // H4: Print_Area drops second area (rows 4..5) cleanly; sortCondition B4:B5 dropped cleanly.
        let (bytes_a, warnings_a) =
            build_one_file(&book, s, &[2, 3], 1, 0, false, "a.xlsx").unwrap();
        assert_valid_ooxml(&bytes_a);
        assert_eq!(warnings_a.len(), 1);
        assert!(
            warnings_a[0].contains("1 个单元格含 #REF!"),
            "duplicate #REF! count: {:?}",
            warnings_a
        );
        let out_a = load_bytes(&bytes_a).unwrap();
        assert!(
            out_a
                .sheet(None)
                .unwrap()
                .cells
                .get(&(3, 3))
                .and_then(|c| c.style)
                == Some(0)
        );

        // Group "乙" keeps rows 4, 5 with leading=0 (header dropped -> H5 zero-split pane omitted!),
        // and H2: VML must keep shape s2 (blue) shifted from row 4 -> row 1, dropping s1 (red)!
        let (bytes_b, _) = build_one_file(&book, s, &[4, 5], 0, 0, false, "b.xlsx").unwrap();
        assert_valid_ooxml(&bytes_b);
        let parts_b = unzip(&bytes_b).unwrap();
        let vml_b = to_text(&parts_b["xl/drawings/vmlDrawing1.vml"]).unwrap();
        assert!(
            !vml_b.contains("background:red"),
            "dropped note shape s1 leaked into VML"
        );
        assert!(
            vml_b.contains("background:blue"),
            "kept note shape s2 missing from VML"
        );
        assert!(
            vml_b.contains("<x:Row>1</x:Row>"),
            "kept note VML row not updated: {vml_b}"
        );
        assert!(
            vml_b.contains("<x:Anchor>1, 0, 1, 0, 3, 0, 4, 0</x:Anchor>"),
            "VML anchor not shifted: {vml_b}"
        );
    }

    #[test]
    fn regression_m2_m5_unrelated_sheet_broken_shared_formula_and_chart_only_drawing() {
        let styles = minimal_styles();
        let good_sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>组</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>甲</t></is></c></row>
  </sheetData>
</worksheet>"#;
        // Sheet2 has a broken shared formula AND a chart-only drawing
        let bad_sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="2"><c r="A2"><f t="shared" si="0" ref="A1:A2">A1+1</f></c></row>
    <row r="1"><c r="A1"><f t="shared" si="0"/></c></row>
  </sheetData>
  <drawing r:id="rIdD"/>
</worksheet>"#;
        let drawing = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor><xdr:graphicFrame><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>"#;
        let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="好表" sheetId="1" r:id="rId1"/><sheet name="坏表" sheetId="2" r:id="rId2"/></sheets>
</workbook>"#;
        let files = vec![
            ("[Content_Types].xml".into(), b"<Types/>".to_vec()),
            ("_rels/.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_OFFICE_DOC}\" Target=\"xl/workbook.xml\"/></Relationships>").into_bytes()),
            ("xl/workbook.xml".into(), workbook.into()),
            ("xl/_rels/workbook.xml.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet2.xml\"/><Relationship Id=\"rId3\" Type=\"{NS_REL_STYLES}\" Target=\"styles.xml\"/></Relationships>").into_bytes()),
            ("xl/styles.xml".into(), styles.into()),
            ("xl/worksheets/sheet1.xml".into(), good_sheet.into()),
            ("xl/worksheets/sheet2.xml".into(), bad_sheet.into()),
            ("xl/worksheets/_rels/sheet2.xml.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rIdD\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/></Relationships>").into_bytes()),
            ("xl/drawings/drawing1.xml".into(), drawing.into()),
        ];
        // Opening workbook succeeds despite Sheet2's broken shared formula!
        let book = load_bytes(&zip_store(&files).unwrap()).unwrap();
        let good = book.sheet(Some("好表")).unwrap();
        let (bytes, _) = build_one_file(&book, good, &[2], 1, 0, false, "good.xlsx").unwrap();
        assert_valid_ooxml(&bytes);
        // Sheet2 chart-only drawing reports "图表", NOT "图片"
        let bad = book.sheet(Some("坏表")).unwrap();
        assert_eq!(bad.unsupported, vec!["图表".to_string()]);
        // Splitting Sheet2 fails on the broken shared formula cell
        assert!(build_one_file(&book, bad, &[1, 2], 0, 0, false, "bad.xlsx").is_err());
    }

    #[test]
    fn regression_h1_c4_multiline_formula_and_large_sheet_linear_render() {
        let styles = minimal_styles();
        let mut sheet_xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>组</t></is></c><c r="B1" t="inlineStr"><is><t>值</t></is></c><c r="C1" t="inlineStr"><is><t>公式</t></is></c></row>"#,
        );
        for row in 2..=3001u32 {
            let grp = if row % 2 == 0 { "甲" } else { "乙" };
            sheet_xml.push_str(&format!(
                "<row r=\"{row}\"><c r=\"A{row}\" t=\"inlineStr\"><is><t>{grp}</t></is></c><c r=\"B{row}\"><v>{row}</v></c><c r=\"C{row}\"><f>IF(B{row}&gt;0,&#10;B{row}*2,&#10;0)</f></c></row>"
            ));
        }
        sheet_xml.push_str("</sheetData></worksheet>");
        let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="大表" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
        let files = vec![
            ("[Content_Types].xml".into(), b"<Types/>".to_vec()),
            ("_rels/.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_OFFICE_DOC}\" Target=\"xl/workbook.xml\"/></Relationships>").into_bytes()),
            ("xl/workbook.xml".into(), workbook.into()),
            ("xl/_rels/workbook.xml.rels".into(), format!("<Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{NS_REL_STYLES}\" Target=\"styles.xml\"/></Relationships>").into_bytes()),
            ("xl/styles.xml".into(), styles.into()),
            ("xl/worksheets/sheet1.xml".into(), sheet_xml.into()),
        ];
        let book = load_bytes(&zip_store(&files).unwrap()).unwrap();
        let sheet = book.sheet(None).unwrap();
        let even_rows: Vec<u32> = (2..=3001).filter(|r| r % 2 == 0).collect();
        let started = std::time::Instant::now();
        let (bytes, _) = build_one_file(&book, sheet, &even_rows, 1, 0, false, "big.xlsx").unwrap();
        assert!(
            started.elapsed().as_secs() < 5,
            "large sheet split took too long: {:?}",
            started.elapsed()
        );
        assert_valid_ooxml(&bytes);
        let out = load_bytes(&bytes).unwrap();
        let out_s = out.sheet(None).unwrap();
        assert_eq!(out_s.max_row, 1501);
        assert!(matches!(
            out.cell_value(out_s, 1501, 3),
            ExcelValue::Formula(text) if text.contains("B1501")
        ));
    }

    #[test]
    fn prefixed_spreadsheet_elements_round_trip_and_rewrite_formulas() {
        let mut book = sample_book();
        book.bits.root_open =
            r#"<x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#
                .into();
        book.shared_strings = Some(parse_shared_strings(
            r#"<x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:si><x:t>甲</x:t></x:si></x:sst>"#
        ).unwrap());
        let source = r#"<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:ext="urn:test">
            <x:sheetData>
                <x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>&lt;x:row&gt;</x:t></x:is></x:c></x:row>
                <x:row r="3" ext:flag="x:row"><x:c r="A3" t="s"><x:v>0</x:v></x:c>
                <x:c r="B3"><x:v>10</x:v></x:c><x:c r="C3"><x:f>B3*2</x:f></x:c></x:row>
            </x:sheetData>
            <x:conditionalFormatting sqref="B3"><x:cfRule type="expression" priority="1"><x:formula>B3&gt;0</x:formula></x:cfRule></x:conditionalFormatting>
            <x:dataValidations count="1"><x:dataValidation type="custom" sqref="C3"><x:formula1>C3&gt;B3</x:formula1></x:dataValidation></x:dataValidations>
        </x:worksheet>"#;
        let sheet = parse_sheet(source, "Data".into(), "visible".into(), 0).unwrap();
        let (bytes, _) = build_one_file(&book, &sheet, &[3], 1, 0, false, "A").unwrap();
        assert_valid_ooxml(&bytes);
        let parts = unzip(&bytes).unwrap();
        let xml = std::str::from_utf8(&parts["xl/worksheets/sheet1.xml"]).unwrap();
        assert!(xml.contains(r#"ext:flag="x:row""#));
        assert!(xml.contains("<formula>B2&gt;0</formula>"));
        assert!(xml.contains("<formula1>C2&gt;B2</formula1>"));
        let out = load_bytes(&bytes).unwrap();
        let s = out.sheet(None).unwrap();
        assert_eq!(out.cell_value(s, 1, 1), ExcelValue::Text("<x:row>".into()));
        assert_eq!(out.cell_value(s, 2, 1), ExcelValue::Text("甲".into()));
        assert_eq!(out.cell_value(s, 2, 3), ExcelValue::Formula("=B2*2".into()));
    }

    #[test]
    fn comments_keep_inherited_namespaces_and_only_referenced_authors() {
        let mut book = sample_book();
        let sheet = &mut book.sheets[0];
        parse_comments(
            sheet,
            r#"<x:comments xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">
            <x:authors><x:author>Excluded</x:author><x:author>保留 &amp; 作者</x:author></x:authors>
            <x:commentList xmlns:test="urn:test">
                <x:comment ref="A3" authorId="0"><x:text><x:t>Secret</x:t></x:text></x:comment>
                <x:comment ref="A4" authorId="1" xr:uid="{00000000-0001-0000-0000-000000000000}" test:flag="1"><x:text><x:t>Kept</x:t></x:text></x:comment>
                <x:comment ref="B4" authorId="1"><x:text><x:t>Also kept</x:t></x:text></x:comment>
            </x:commentList>
        </x:comments>"#,
        );
        let (bytes, _) = build_one_file(&book, &book.sheets[0], &[4], 1, 0, false, "A").unwrap();
        assert_valid_ooxml(&bytes);
        let parts = unzip(&bytes).unwrap();
        let raw = std::str::from_utf8(&parts["xl/comments/comment1.xml"]).unwrap();
        assert!(!raw.contains("Excluded") && !raw.contains("Secret"));
        assert!(raw.contains("xr:uid=") && raw.contains("test:flag="));
        let out = load_bytes(&bytes).unwrap();
        let result = out.sheet(None).unwrap();
        assert_eq!(result.authors, ["保留 & 作者"]);
        assert_eq!(result.notes.len(), 2);
        assert!(result
            .notes
            .iter()
            .all(|note| note.row == 2 && note.raw.contains(r#"authorId="0""#)));

        // Never assign a missing author to the first person in the source file.
        let bad_note = &mut book.sheets[0].notes[1];
        bad_note.raw = bad_note.raw.replace(r#"authorId="1""#, "");
        let err = build_one_file(&book, &book.sheets[0], &[4], 1, 0, false, "A").unwrap_err();
        assert!(err.to_string().contains("批注作者索引"));
    }
}
