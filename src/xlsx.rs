//! Read and write xlsx packages.
//!
//! Cells keep their original style indexes and the workbook keeps the original `styles.xml`,
//! shared strings and theme, so fonts, borders, fills, number formats and rich text survive.
//! What changes is the sheet grid: kept rows or columns are renumbered and formulas,
//! merges, print settings, filters, names and comments follow them.

use crate::dates::{builtin_number_format, from_excel, is_date_format, ExcelValue};
use crate::error::{Error, Result};
use crate::formula::{bisect_left, bisect_right, translate_formula, Mapper};
use crate::refs::{column_index, column_letter, parse_cell};
use crate::xmlutil::{
    attr, element_text, ensure_xmlns_r, escape_text, local_name, map_element_text, open_and_inner,
    parse_start_tag, remove_attr, render_start_tag, set_attr, StartTag,
};
use roxmltree::Node;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::io::{Cursor, Read, Write};
use std::path::Path;

const NS_REL_SHEET: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const NS_REL_STYLES: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const NS_REL_THEME: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
const NS_REL_SST: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
const NS_REL_HYPER: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const NS_REL_COMMENTS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const NS_REL_VML: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
const NS_PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_OFFICE_DOC: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const NS_CORE: &str = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const NS_APP: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";

type AttrList = Vec<(String, String)>;
type PlacedCells = BTreeMap<(u32, u32), (String, (u32, u32))>;
type HyperRels = Vec<(String, String)>;

#[derive(Clone, Debug)]
enum FormulaKind {
    Normal(String),
    Shared { si: u32, text: Option<String> },
    Array,
}

#[derive(Clone, Debug)]
struct Cell {
    open: String,
    inner: String,
    formula: Option<FormulaKind>,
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
    auto_filter: Option<AutoFilter>,
    conditionals: Vec<CfBlock>,
    validations: Vec<String>,
    hyperlinks: Vec<Hyperlink>,
    notes: Vec<Note>,
    authors: Vec<String>,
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
    ext_lst: Option<String>,
    extras: Vec<String>,
    pub unsupported: Vec<String>,
    pub max_row: u32,
    pub max_col: u32,
}

#[derive(Clone, Debug)]
struct WorkbookBits {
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
    shared_strings_xml: Option<Vec<u8>>,
    shared_strings: Vec<String>,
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
        let Some(cell) = sheet.cells.get(&(row, col)) else {
            return ExcelValue::Empty;
        };
        if let Some(formula) = &cell.formula {
            let text = match formula {
                FormulaKind::Normal(text) | FormulaKind::Shared { text: Some(text), .. } => text.clone(),
                FormulaKind::Shared { text: None, .. } => String::new(),
                FormulaKind::Array => String::new(),
            };
            let shown = if text.starts_with('=') { text } else { format!("={text}") };
            return ExcelValue::Formula(shown);
        }
        let tag = parse_start_tag(&cell.open);
        let kind = attr(&tag.attrs, "t").unwrap_or("");
        match kind {
            "b" => ExcelValue::Bool(element_text(&cell.inner, "v").as_deref() == Some("1")),
            "e" => ExcelValue::Error(element_text(&cell.inner, "v").unwrap_or_else(|| "#N/A".into())),
            "s" => {
                let index = element_text(&cell.inner, "v").and_then(|text| text.parse::<usize>().ok());
                index
                    .and_then(|index| self.shared_strings.get(index))
                    .cloned()
                    .map(ExcelValue::Text)
                    .unwrap_or(ExcelValue::Empty)
            }
            "inlineStr" | "str" => {
                let text = all_text(&cell.inner, "t");
                if text.is_empty() {
                    ExcelValue::Empty
                } else {
                    ExcelValue::Text(text)
                }
            }
            "d" => element_text(&cell.inner, "v")
                .map(ExcelValue::Text)
                .unwrap_or(ExcelValue::Empty),
            _ => self.number_value(cell),
        }
    }

    fn number_value(&self, cell: &Cell) -> ExcelValue {
        let Some(raw) = element_text(&cell.inner, "v") else {
            return ExcelValue::Empty;
        };
        let Ok(number) = raw.parse::<f64>() else {
            return ExcelValue::Text(raw);
        };
        let format = self.number_format(cell.style);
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
    pub fn resolve_merge(&self, row: u32, col: u32) -> (u32, u32) {
        for (r1, c1, r2, c2) in &self.merges {
            if *r1 <= row && row <= *r2 && *c1 <= col && col <= *c2 {
                return (*r1, *c1);
            }
        }
        (row, col)
    }

    fn is_merge_slave(&self, row: u32, col: u32) -> bool {
        self.merges.iter().any(|(r1, c1, r2, c2)| {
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
    if parts.keys().any(|name| name.replace('\\', "/").ends_with("vbaProject.bin")) {
        // Still load the book so the caller can report VBA together with other blockers.
    }
    let vba = parts.keys().any(|name| name.replace('\\', "/").ends_with("vbaProject.bin"));
    let workbook_path = find_workbook(&parts)?;
    let workbook_xml = to_text(parts.get(&workbook_path).ok_or_else(|| Error::msg("xlsx 中没有 workbook.xml"))?)?;
    let rels_path = rels_for(&workbook_path);
    let rels_xml = parts.get(&rels_path).map(|bytes| to_text(bytes)).transpose()?.unwrap_or_default();
    let rels = parse_rels(&rels_xml);
    let doc = roxmltree::Document::parse(&workbook_xml)?;
    let root = doc.root_element();
    let mut bits = WorkbookBits {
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
    let shared_strings_xml = sst_target
        .as_deref()
        .map(|target| resolve_target(&workbook_path, target))
        .and_then(|path| parts.get(&path).cloned());
    let shared_strings = shared_strings_xml
        .as_ref()
        .map(|bytes| parse_shared_strings(&to_text(bytes).unwrap_or_default()))
        .unwrap_or_default();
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
        let sheet_rels = parse_rels(&parts.get(&rels_for(&path)).map(|bytes| to_text(bytes).unwrap_or_default()).unwrap_or_default());
        attach_sheet_parts(&mut sheet, &path, &sheet_rels, &parts);
        sheets.push(sheet);
    }
    Ok(Book {
        epoch_1904,
        sheets,
        defined_names,
        styles_xml,
        shared_strings_xml,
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
    tab_selected: bool,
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
    let included = crate::group::included_indices(
        if by_columns { sheet.max_col } else { sheet.max_row },
        indexes,
        leading,
        trailing,
    );
    let built = build_one(book, sheet, &included, by_columns, &sheet.name, false, true)?;
    let warnings = warning_lines(&built.ref_cells, &built.title, false, label);
    let bytes = package(book, &[built])?;
    Ok((bytes, warnings))
}

pub fn build_combined_file(
    book: &Book,
    sheet: &Sheet,
    groups: &[(String, Vec<u32>)],
    leading: u32,
    trailing: u32,
    by_columns: bool,
    file_name: &str,
) -> Result<(Vec<u8>, Vec<String>, Vec<String>)> {
    let titles = crate::names::plan_sheet_titles(&groups.iter().map(|(name, _)| name.clone()).collect::<Vec<_>>());
    let mut built = Vec::new();
    for (index, ((_, indexes), title)) in groups.iter().zip(titles.iter()).enumerate() {
        let included = crate::group::included_indices(
            if by_columns { sheet.max_col } else { sheet.max_row },
            indexes,
            leading,
            trailing,
        );
        built.push(build_one(book, sheet, &included, by_columns, title, true, index == 0)?);
    }
    let mut warnings = Vec::new();
    for item in &built {
        warnings.extend(warning_lines(&item.ref_cells, &item.title, true, file_name));
    }
    let bytes = package(book, &built)?;
    Ok((bytes, warnings, titles))
}

fn warning_lines(cells: &[String], sheet_title: &str, single: bool, file_name: &str) -> Vec<String> {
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

pub fn warnings_for(cells: &[String], sheet_title: &str, single: bool, file_name: &str) -> Vec<String> {
    warning_lines(cells, sheet_title, single, file_name)
}

fn build_one(
    book: &Book,
    sheet: &Sheet,
    included: &[u32],
    by_columns: bool,
    title: &str,
    local_names: bool,
    tab_selected: bool,
) -> Result<BuiltSheet> {
    let mut mapper = Mapper::new(included, by_columns, &sheet.name, title);
    let mut placed: PlacedCells = BTreeMap::new();
    let mut ref_cells = Vec::new();
    for ((row, col), cell) in &sheet.cells {
        if sheet.is_merge_slave(*row, *col) {
            continue;
        }
        let axis = if by_columns { *col } else { *row };
        if !mapper.mapping.contains_key(&axis) {
            continue;
        }
        let (new_row, new_col) = mapped_point(*row, *col, &mapper);
        let xml = render_cell(cell, new_row, new_col, &mut mapper, &mut ref_cells)?;
        placed.insert((new_row, new_col), (xml, (*row, *col)));
    }
    let mut merge_refs = Vec::new();
    for (r1, c1, r2, c2) in &sheet.merges {
        let Some((nr1, nc1, nr2, nc2)) = map_bounds(*r1, *c1, *r2, *c2, &mapper) else {
            continue;
        };
        if let Some(anchor) = sheet.cells.get(&(*r1, *c1)) {
            let xml = render_cell(anchor, nr1, nc1, &mut mapper, &mut ref_cells)?;
            placed.insert((nr1, nc1), (xml, (*r1, *c1)));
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
    let filter_xml = sheet.auto_filter.as_ref().and_then(|filter| render_filter(filter, &mut mapper).ok().flatten());
    let merges_xml = render_merges(&merge_refs);
    let cf_xml = render_conditionals(&sheet.conditionals, &mut mapper)?;
    let dv_xml = render_validations(&sheet.validations, &mut mapper)?;
    let (hyper_xml, hyper_rels) = render_hyperlinks(&sheet.hyperlinks, &placed, &mut mapper)?;
    let (comments_xml, vml_xml) = render_notes(sheet, &placed)?;
    let row_breaks = sheet.row_breaks.as_ref().and_then(|item| render_breaks(item, &mapper));
    let col_breaks = sheet.col_breaks.as_ref().and_then(|item| render_breaks(item, &mapper));
    let names = resolve_names(book, sheet, &mut mapper, local_names, filter_xml.is_some())?;
    let sheet_xml = render_sheet_xml(sheet, &placed, &row_open, cols_xml.as_deref(), filter_xml.as_deref(), merges_xml.as_deref(), &cf_xml, dv_xml.as_deref(), hyper_xml.as_deref(), row_breaks.as_deref(), col_breaks.as_deref(), comments_xml.is_some(), &mapper, tab_selected);
    Ok(BuiltSheet {
        title: title.to_string(),
        xml: sheet_xml,
        names,
        ref_cells,
        comments_xml,
        vml_xml,
        hyper_rels,
        tab_selected,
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
) -> Result<String> {
    let reference = format!("{}{row}", column_letter(col));
    let mut tag = parse_start_tag(&cell.open);
    set_attr(&mut tag.attrs, "r", reference.clone());
    tag.self_closing = false;
    if let Some(formula) = &cell.formula {
        if matches!(formula, FormulaKind::Array) {
            return Err(Error::msg("暂不支持数组公式或数据表公式，请先转换为值。"));
        }
        let text = match formula {
            FormulaKind::Normal(text) => text.clone(),
            FormulaKind::Shared { text, .. } => text.clone().unwrap_or_default(),
            FormulaKind::Array => String::new(),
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
    let open = render_start_tag(&tag);
    let kind = attr(&tag.attrs, "t").unwrap_or("");
    if kind == "e" && element_text(&cell.inner, "v").as_deref() == Some("#REF!") {
        ref_cells.push(reference);
    }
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
    let mut pieces: Vec<(u32, u32, AttrList)> = Vec::new();
    for span in cols {
        for col in span.min..=span.max {
            let Some(new_col) = mapper.mapping.get(&col).copied() else {
                continue;
            };
            // One record per kept column. A merged min/max range is easy for Excel to
            // read, but openpyxl only surfaces the first column of a range in its dict.
            pieces.push((new_col, new_col, span.attrs.clone()));
        }
    }
    if pieces.is_empty() {
        return String::new();
    }
    let mut xml = String::from("<cols>");
    for (min, max, attrs) in pieces {
        let mut tag = StartTag {
            name: "col".into(),
            attrs,
            self_closing: true,
        };
        set_attr(&mut tag.attrs, "min", min.to_string());
        set_attr(&mut tag.attrs, "max", max.to_string());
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

fn render_filter(filter: &AutoFilter, mapper: &mut Mapper) -> Result<Option<String>> {
    let refer = map_sqref(&filter.refer, mapper);
    if refer.is_empty() {
        return Ok(None);
    }
    let mut columns = Vec::new();
    if mapper.by_columns {
        let old_start = range_bounds(&filter.refer).map(|bounds| bounds.1).unwrap_or(1);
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
        columns.extend(filter.columns.iter().map(|column| column.raw.clone()));
    }
    let mut xml = format!("<autoFilter ref=\"{}\">", crate::xmlutil::escape_attr(&refer));
    for column in columns {
        xml.push_str(&column);
    }
    if let Some(sort) = &filter.sort_xml {
        xml.push_str(&map_ref_attributes(sort, mapper)?);
    }
    xml.push_str("</autoFilter>");
    Ok(Some(xml))
}

fn map_ref_attributes(xml: &str, mapper: &mut Mapper) -> Result<String> {
    let mut out = String::new();
    let mut rest = xml;
    while let Some(pos) = rest.find("ref=\"") {
        out.push_str(&rest[..pos]);
        let after = &rest[pos + 5..];
        let Some(end) = after.find('"') else {
            out.push_str(&rest[pos..]);
            break;
        };
        let value = crate::xmlutil::unescape(&after[..end]);
        let mapped = mapper.reference(&value).unwrap_or(value);
        out.push_str("ref=\"");
        out.push_str(&crate::xmlutil::escape_attr(&mapped));
        out.push('"');
        rest = &after[end + 1..];
    }
    out.push_str(rest);
    Ok(out)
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
        for piece in block.sqref.split_whitespace() {
            let Some((r1, c1, r2, c2)) = range_bounds(piece) else {
                continue;
            };
            let Some((nr1, nc1, nr2, nc2)) = map_bounds(r1, c1, r2, c2, mapper) else {
                continue;
            };
            let (old_anchor, new_anchor) = anchors(mapper, r1, c1);
            let sqref = format_range(nr1, nc1, nr2, nc2);
            xml.push_str(&format!("<conditionalFormatting sqref=\"{sqref}\">"));
            for rule in &block.rules {
                let rewritten = map_element_text(rule, "formula", |text| mapper.map_rule_formula(text, &old_anchor, &new_anchor))?;
                xml.push_str(&rewrite_cfvo(&rewritten, mapper, &old_anchor, &new_anchor)?);
            }
            xml.push_str("</conditionalFormatting>");
        }
    }
    Ok(xml)
}

fn anchors(mapper: &Mapper, row: u32, col: u32) -> (String, String) {
    let old = format!("{}{row}", column_letter(col));
    let new = if mapper.by_columns {
        let pos = bisect_left(&mapper.indices, col).min(mapper.indices.len().saturating_sub(1));
        let retained = mapper.indices.get(pos).copied().unwrap_or(col);
        format!("{}{row}", column_letter(retained))
    } else {
        let pos = bisect_left(&mapper.indices, row).min(mapper.indices.len().saturating_sub(1));
        let retained = mapper.indices.get(pos).copied().unwrap_or(row);
        format!("{}{retained}", column_letter(col))
    };
    (old, new)
}

fn rewrite_cfvo(xml: &str, mapper: &mut Mapper, old_anchor: &str, new_anchor: &str) -> Result<String> {
    let mut out = String::new();
    let mut rest = xml;
    while let Some(pos) = rest.find("<cfvo") {
        out.push_str(&rest[..pos]);
        let after = &rest[pos..];
        let Some(end) = after.find('>') else {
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
        for piece in sqref.split_whitespace() {
            let Some((r1, c1, r2, c2)) = range_bounds(piece) else {
                continue;
            };
            let Some((nr1, nc1, nr2, nc2)) = map_bounds(r1, c1, r2, c2, mapper) else {
                continue;
            };
            let (old_anchor, new_anchor) = anchors(mapper, r1, c1);
            let mut element = map_element_text(raw, "formula1", |text| mapper.map_rule_formula(text, &old_anchor, &new_anchor))?;
            element = map_element_text(&element, "formula2", |text| mapper.map_rule_formula(text, &old_anchor, &new_anchor))?;
            let (open, inner) = open_and_inner(&element);
            let mut tag = parse_start_tag(&open);
            set_attr(&mut tag.attrs, "sqref", format_range(nr1, nc1, nr2, nc2));
            tag.self_closing = false;
            items.push(format!("{}{}</{}>", render_start_tag(&tag), inner, tag.name));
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
        .filter_map(|note| winners.get(&(note.row, note.col)).map(|(row, col)| (note.clone(), *row, *col)))
        .collect();
    if kept.is_empty() {
        return Ok((None, None));
    }
    let mut authors = String::from("<authors>");
    for author in &sheet.authors {
        authors.push_str(&format!("<author>{}</author>", escape_text(author)));
    }
    if sheet.authors.is_empty() {
        authors.push_str("<author></author>");
    }
    authors.push_str("</authors>");
    let mut list = String::from("<commentList>");
    for (note, row, col) in &kept {
        let (open, inner) = open_and_inner(&note.raw);
        let mut tag = parse_start_tag(&open);
        set_attr(&mut tag.attrs, "ref", format!("{}{row}", column_letter(*col)));
        tag.self_closing = false;
        list.push_str(&render_start_tag(&tag));
        list.push_str(&inner);
        list.push_str("</comment>");
    }
    list.push_str("</commentList>");
    let comments = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{authors}{list}</comments>"
    );
    let vml = sheet.vml.as_ref().map(|vml| rewrite_vml(vml, &kept));
    Ok((Some(comments), vml))
}

fn rewrite_vml(vml: &str, kept: &[(Note, u32, u32)]) -> String {
    let shapes = shape_spans(vml);
    let note_shapes: Vec<(usize, usize)> = shapes
        .into_iter()
        .filter(|(start, end)| vml[*start..*end].contains("Row"))
        .collect();
    if note_shapes.len() != kept.len() && note_shapes.is_empty() {
        return vml.to_string();
    }
    if note_shapes.len() < kept.len() {
        return vml.to_string();
    }
    let mut out = String::new();
    let mut cursor = 0usize;
    for (index, (start, end)) in note_shapes.iter().enumerate() {
        out.push_str(&vml[cursor..*start]);
        if index < kept.len() {
            let (_, row, col) = &kept[index];
            out.push_str(&set_vml_anchor(&vml[*start..*end], row.saturating_sub(1), col.saturating_sub(1)));
        }
        cursor = *end;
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
            let name_end = rest.find(|ch: char| ch.is_whitespace() || ch == '>').unwrap_or(0);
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

fn set_vml_anchor(shape: &str, row: u32, col: u32) -> String {
    fn replace_first(xml: &str, tag: &str, value: u32) -> String {
        let marker = format!(":{tag}>");
        let Some(pos) = xml.find(&marker).or_else(|| xml.find(&format!("<{tag}>")).map(|_| 0)) else {
            return xml.to_string();
        };
        let start = if xml[pos..].starts_with(&marker) { pos + marker.len() } else { pos };
        // Find the element more carefully.
        let pattern = format!("<{tag}>");
        let prefixed = xml.find(&format!(":{tag}>"));
        let (content_at, close) = if let Some(pref) = prefixed {
            let content = pref + format!(":{tag}>").len();
            (content, format!("</{}>", &xml[xml[..pref].rfind('<').map(|p| p + 1).unwrap_or(0)..pref + 1 + tag.len()]))
        } else if let Some(plain) = xml.find(&pattern) {
            (plain + pattern.len(), format!("</{tag}>"))
        } else {
            return xml.to_string();
        };
        let _ = (start, close, content_at, value);
        xml.to_string()
    }
    let _ = replace_first;
    let with_row = replace_tagged_number(shape, "Row", row);
    replace_tagged_number(&with_row, "Column", col)
}

fn replace_tagged_number(xml: &str, tag: &str, value: u32) -> String {
    let needle = format!(":{tag}>");
    let (content_at, close_at) = if let Some(pos) = xml.find(&needle) {
        let content = pos + needle.len();
        let after = &xml[content..];
        let Some(end) = after.find('<') else {
            return xml.to_string();
        };
        (content, content + end)
    } else if let Some(pos) = xml.find(&format!("<{tag}>")) {
        let content = pos + tag.len() + 2;
        let after = &xml[content..];
        let Some(end) = after.find('<') else {
            return xml.to_string();
        };
        (content, content + end)
    } else {
        return xml.to_string();
    };
    format!("{}{}{}", &xml[..content_at], value, &xml[close_at..])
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
    let name = if breaks.rows { "rowBreaks" } else { "colBreaks" };
    let mut xml = format!("<{name} count=\"{}\" manualBreakCount=\"{}\">", kept.len(), kept.len());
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
    for special in ["_xlnm.Print_Titles", "_xlnm.Print_Area", "_xlnm._FilterDatabase"] {
        if special == "_xlnm._FilterDatabase" && !keep_filter {
            continue;
        }
        if let Some(def) = available.get(&special.to_lowercase()) {
            let text = mapper.formula(&def.text)?;
            if text.contains("#REF!") && !text.contains('!') && text == "#REF!" {
                continue;
            }
            if text.split(',').all(|part| part.trim() == "#REF!" || part.trim().ends_with("!#REF!")) {
                continue;
            }
            emitted_keys.insert(def.name.to_lowercase());
            emitted.push(DefinedName {
                name: def.name.clone(),
                text,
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
        if emitted_keys.contains(&next.to_lowercase()) || next.to_lowercase().starts_with("_xlnm.") {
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
    has_comments: bool,
    mapper: &Mapper,
    tab_selected: bool,
) -> String {
    let mut xml = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    xml.push_str(&ensure_xmlns_r(&sheet.root_open));
    if let Some(sheet_pr) = &sheet.sheet_pr {
        xml.push_str(sheet_pr);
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
    for extra in &sheet.extras {
        xml.push_str(extra);
    }
    if has_comments {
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
    set_attr(&mut attrs, "tabSelected", if tab_selected { "1" } else { "0" });
    let view_id = attr(&attrs, "workbookViewId").unwrap_or("0").to_string();
    set_attr(&mut attrs, "workbookViewId", view_id);
    let mut xml = format!("<sheetViews><sheetView{}>", render_attrs(&attrs));
    if let Some((row, col)) = sheet.freeze {
        let (row, col) = if mapper.by_columns {
            (row, bisect_left(&mapper.indices, col) as u32 + 1)
        } else {
            (bisect_left(&mapper.indices, row) as u32 + 1, col)
        };
        let cell = format!("{}{row}", column_letter(col));
        let x_split = col.saturating_sub(1);
        let y_split = row.saturating_sub(1);
        let pane = match (x_split > 0, y_split > 0) {
            (true, true) => "bottomRight",
            (true, false) => "topRight",
            (false, true) => "bottomLeft",
            (false, false) => "bottomRight",
        };
        xml.push_str(&format!(
            "<pane xSplit=\"{x_split}\" ySplit=\"{y_split}\" topLeftCell=\"{cell}\" activePane=\"{pane}\" state=\"frozen\"/>"
        ));
        xml.push_str(&format!("<selection pane=\"{pane}\" activeCell=\"{cell}\" sqref=\"{cell}\"/>"));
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

fn render_sheet_data(
    placed: &PlacedCells,
    row_open: &BTreeMap<u32, String>,
) -> String {
    let mut rows: BTreeSet<u32> = row_open.keys().copied().collect();
    rows.extend(placed.keys().map(|(row, _)| *row));
    let mut xml = String::from("<sheetData>");
    for row in rows {
        let open = row_open
            .get(&row)
            .cloned()
            .unwrap_or_else(|| format!("<row r=\"{row}\">"));
        xml.push_str(&open);
        for ((cell_row, _), (cell_xml, _)) in placed {
            if *cell_row == row {
                xml.push_str(cell_xml);
            }
        }
        xml.push_str("</row>");
    }
    xml.push_str("</sheetData>");
    xml
}

fn package(book: &Book, sheets: &[BuiltSheet]) -> Result<Vec<u8>> {
    let mut files: Vec<(String, Vec<u8>)> = Vec::new();
    files.push(("[Content_Types].xml".into(), content_types(book, sheets).into_bytes()));
    files.push(("xl/styles.xml".into(), book.styles_xml.clone()));
    if let Some(sst) = &book.shared_strings_xml {
        files.push(("xl/sharedStrings.xml".into(), sst.clone()));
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
            files.push((format!("xl/comments/comment{}.xml", index + 1), comments.clone().into_bytes()));
        }
        if let Some(vml) = &sheet.vml_xml {
            files.push((format!("xl/drawings/vmlDrawing{}.vml", index + 1), vml.clone().into_bytes()));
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
    files.push(("xl/workbook.xml".into(), workbook_xml(book, sheets, &workbook_names).into_bytes()));
    files.push(("xl/_rels/workbook.xml.rels".into(), workbook_rels(book, sheets.len()).into_bytes()));
    files.push(("_rels/.rels".into(), root_rels().into_bytes()));
    zip_store(&files)
}

fn content_types(book: &Book, sheets: &[BuiltSheet]) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>",
    );
    xml.push_str("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
    xml.push_str("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
    if book.shared_strings_xml.is_some() {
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
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
    );
    if let Some(version) = &book.bits.file_version {
        xml.push_str(version);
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
    if let Some(sharing) = &book.bits.file_sharing {
        xml.push_str(sharing);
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
    let _ = sheets.iter().any(|sheet| sheet.tab_selected);
    xml
}

fn workbook_rels(book: &Book, sheet_count: usize) -> String {
    let mut rels = Vec::new();
    for index in 0..sheet_count {
        rels.push(format!(
            "<Relationship Id=\"rId{}\" Type=\"{NS_REL_SHEET}\" Target=\"worksheets/sheet{}.xml\"/>",
            index + 1,
            index + 1
        ));
    }
    let mut next = sheet_count + 1;
    rels.push(format!("<Relationship Id=\"rId{next}\" Type=\"{NS_REL_STYLES}\" Target=\"styles.xml\"/>"));
    next += 1;
    if book.shared_strings_xml.is_some() {
        rels.push(format!("<Relationship Id=\"rId{next}\" Type=\"{NS_REL_SST}\" Target=\"sharedStrings.xml\"/>"));
        next += 1;
    }
    if let Some((path, _)) = &book.theme {
        let target = path.strip_prefix("xl/").unwrap_or(path);
        rels.push(format!("<Relationship Id=\"rId{next}\" Type=\"{NS_REL_THEME}\" Target=\"{target}\"/>"));
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{NS_PKG_REL}\">{}</Relationships>",
        rels.join("")
    )
}

fn root_rels() -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"{NS_PKG_REL}\"><Relationship Id=\"rId1\" Type=\"{NS_OFFICE_DOC}\" Target=\"xl/workbook.xml\"/><Relationship Id=\"rId2\" Type=\"{NS_CORE}\" Target=\"docProps/core.xml\"/><Relationship Id=\"rId3\" Type=\"{NS_APP}\" Target=\"docProps/app.xml\"/></Relationships>"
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
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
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
    let mut parts: Vec<&str> = base.rsplit_once('/').map(|(dir, _)| dir.split('/').collect()).unwrap_or_default();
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
    rels.iter().find(|rel| rel.kind == kind).map(|rel| rel.target.clone())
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
            local_sheet: child.attribute("localSheetId").and_then(|text| text.parse().ok()),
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
                if let (Some(id), Some(code)) = (node.attribute("numFmtId"), node.attribute("formatCode")) {
                    if let Ok(id) = id.parse::<u32>() {
                        custom.insert(id, code.to_string());
                    }
                }
            }
            "cellXfs" => {
                for xf in node.children().filter(|child| child.is_element() && child.tag_name().name() == "xf") {
                    xfs.push(xf.attribute("numFmtId").and_then(|text| text.parse().ok()).unwrap_or(0));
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

fn parse_shared_strings(xml: &str) -> Vec<String> {
    let Ok(doc) = roxmltree::Document::parse(xml) else {
        return Vec::new();
    };
    doc.root_element()
        .children()
        .filter(|node| node.is_element() && node.tag_name().name() == "si")
        .map(shared_text)
        .collect()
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

fn all_text(xml: &str, tag: &str) -> String {
    let mut out = String::new();
    let mut rest = xml;
    let start = format!("<{tag}");
    let end = format!("</{tag}>");
    while let Some(pos) = rest.find(&start) {
        let after = &rest[pos + start.len()..];
        let Some(gt) = after.find('>') else { break };
        if after[..gt].trim_end().ends_with('/') {
            rest = &after[gt + 1..];
            continue;
        }
        let body = &after[gt + 1..];
        let Some(stop) = body.find(&end) else { break };
        out.push_str(&crate::xmlutil::unescape(&body[..stop]));
        rest = &body[stop + end.len()..];
    }
    out
}

fn parse_sheet(xml: &str, name: String, state: String, index: u32) -> Result<Sheet> {
    let doc = roxmltree::Document::parse(xml)?;
    let root = doc.root_element();
    let root_open = {
        let slice = node_slice(xml, root);
        let (open, _) = open_and_inner(slice);
        if open.is_empty() {
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">".to_string()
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
        auto_filter: None,
        conditionals: Vec::new(),
        validations: Vec::new(),
        hyperlinks: Vec::new(),
        notes: Vec::new(),
        authors: Vec::new(),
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
        ext_lst: None,
        extras: Vec::new(),
        unsupported: Vec::new(),
        max_row: 1,
        max_col: 1,
    };
    for child in root.children().filter(|node| node.is_element()) {
        let raw = node_slice(xml, child).to_string();
        match child.tag_name().name() {
            "sheetPr" => sheet.sheet_pr = Some(raw),
            "sheetFormatPr" => sheet.sheet_format = Some(raw),
            "sheetCalcPr" => sheet.sheet_calc = Some(raw),
            "sheetProtection" => sheet.protection = Some(raw),
            "phoneticPr" => sheet.phonetic = Some(raw),
            "printOptions" => sheet.print_options = Some(raw),
            "pageMargins" => sheet.page_margins = Some(raw),
            "pageSetup" => sheet.page_setup = Some(raw),
            "headerFooter" => sheet.header_footer = Some(raw),
            "cols" => {
                sheet.cols = parse_cols(child);
                sheet.cols_raw = Some(raw);
            }
            "sheetData" => parse_rows(&mut sheet, child, xml),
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
            "legacyDrawing" => {}
            "drawing" | "picture" => classify_pending(&mut sheet, "图片"),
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
            "ignoredErrors" | "customProperties" => sheet.extras.push(raw),
            other if other.ends_with("pivotTables") || other.contains("pivot") => {
                push_unique(&mut sheet.unsupported, "数据透视表");
            }
            _ => sheet.extras.push(raw),
        }
    }
    expand_shared(&mut sheet)?;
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

fn classify_pending(sheet: &mut Sheet, label: &str) {
    push_unique(&mut sheet.unsupported, label);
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
            let max = col.attribute("max").unwrap_or(col.attribute("min")?).parse().ok()?;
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

fn parse_rows(sheet: &mut Sheet, node: Node, xml: &str) {
    for row in node.children().filter(|child| child.is_element() && child.tag_name().name() == "row") {
        let row_index = row.attribute("r").and_then(|text| text.parse().ok()).unwrap_or(0);
        let (open, _) = open_and_inner(node_slice(xml, row));
        if row_index > 0 {
            sheet.rows.insert(row_index, open);
        }
        let mut next_col = 1u32;
        for cell in row.children().filter(|child| child.is_element() && child.tag_name().name() == "c") {
            let slice = node_slice(xml, cell);
            let (open, inner) = open_and_inner(slice);
            let tag = parse_start_tag(&open);
            let reference = attr(&tag.attrs, "r").unwrap_or("");
            let (col, row_from_ref) = if let Some(parsed) = parse_cell(&reference.replace('$', "")) {
                (column_index(&parsed.col).unwrap_or(next_col), parsed.row)
            } else {
                (next_col, row_index)
            };
            let row_index = if row_from_ref > 0 { row_from_ref } else { row_index };
            next_col = col + 1;
            let style = attr(&tag.attrs, "s").and_then(|text| text.parse().ok());
            let formula = parse_formula(&inner);
            sheet.cells.insert(
                (row_index, col),
                Cell { open, inner, formula, style },
            );
        }
    }
}

fn parse_formula(inner: &str) -> Option<FormulaKind> {
    let start = inner.find("<f")?;
    let after = &inner[start + 2..];
    let gt = after.find('>')?;
    let head = &after[..gt];
    if head.trim_end().ends_with('/') {
        let attrs = parse_start_tag(&format!("<f{head}>")).attrs;
        let si = attr(&attrs, "si").and_then(|text| text.parse().ok()).unwrap_or(0);
        return Some(match attr(&attrs, "t") {
            Some("array") | Some("dataTable") => FormulaKind::Array,
            Some("shared") => FormulaKind::Shared { si, text: None },
            _ => FormulaKind::Normal(String::new()),
        });
    }
    let body = &after[gt + 1..];
    let end = body.find("</f>")?;
    let text = crate::xmlutil::unescape(&body[..end]);
    let attrs = parse_start_tag(&format!("<f{}>", head.trim_end_matches('/'))).attrs;
    Some(match attr(&attrs, "t") {
        Some("array") | Some("dataTable") => FormulaKind::Array,
        Some("shared") => FormulaKind::Shared {
            si: attr(&attrs, "si").and_then(|value| value.parse().ok()).unwrap_or(0),
            text: Some(text),
        },
        _ => FormulaKind::Normal(text),
    })
}

fn expand_shared(sheet: &mut Sheet) -> Result<()> {
    let mut masters: HashMap<u32, (u32, u32, String)> = HashMap::new();
    for ((row, col), cell) in &sheet.cells {
        if let Some(FormulaKind::Shared { si, text: Some(text) }) = &cell.formula {
            masters.insert(*si, (*row, *col, text.clone()));
        }
    }
    let coords: Vec<(u32, u32)> = sheet.cells.keys().copied().collect();
    for (row, col) in coords {
        let kind = sheet.cells.get(&(row, col)).and_then(|cell| cell.formula.clone());
        if let Some(FormulaKind::Shared { si, text }) = kind {
            let Some((master_row, master_col, master_text)) = masters.get(&si).cloned().or_else(|| {
                text.map(|text| (row, col, text))
            }) else {
                continue;
            };
            let origin = format!("{}{master_row}", column_letter(master_col));
            let dest = format!("{}{row}", column_letter(col));
            let shifted = translate_formula(&format!("={master_text}"), &origin, &dest)
                .map_err(|_| Error::msg(format!("无法安全解析公式：{master_text}")))?;
            if let Some(cell) = sheet.cells.get_mut(&(row, col)) {
                cell.formula = Some(FormulaKind::Normal(shifted.trim_start_matches('=').to_string()));
            }
        }
    }
    Ok(())
}

fn parse_auto_filter(node: Node, xml: &str) -> AutoFilter {
    let mut columns = Vec::new();
    let mut sort_xml = None;
    for child in node.children().filter(|child| child.is_element()) {
        match child.tag_name().name() {
            "filterColumn" => columns.push(FilterCol {
                col_id: child.attribute("colId").and_then(|text| text.parse().ok()).unwrap_or(0),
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
        let Some(refer) = link.attribute("ref") else { continue };
        let Some((r1, c1, _, _)) = range_bounds(refer) else { continue };
        sheet.hyperlinks.push(Hyperlink {
            row: r1,
            col: c1,
            location: link.attribute("location").map(str::to_string),
            target: None,
            tooltip: link.attribute("tooltip").map(str::to_string),
            display: link.attribute("display").map(str::to_string),
            // The relationship id is resolved once sheet rels are known.
        });
        if let Some(id) = link.attributes().find(|item| item.name() == "id").map(|item| item.value().to_string()) {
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
    let Some(view) = node.children().find(|child| child.is_element() && child.tag_name().name() == "sheetView") else {
        return;
    };
    sheet.view_attrs = view
        .attributes()
        .map(|item| (item.name().to_string(), item.value().to_string()))
        .collect();
    if let Some(pane) = view.children().find(|child| child.is_element() && child.tag_name().name() == "pane") {
        if pane.attribute("state") == Some("frozen") {
            if let Some(cell) = pane.attribute("topLeftCell") {
                if let Some(parsed) = parse_cell(&cell.replace('$', "")) {
                    if let Some(col) = column_index(&parsed.col) {
                        sheet.freeze = Some((parsed.row, col));
                    }
                }
            }
        }
    }
}

fn attach_sheet_parts(sheet: &mut Sheet, sheet_path: &str, rels: &[Rel], parts: &HashMap<String, Vec<u8>>) {
    // Hyperlink relationship ids were stashed in `target` temporarily.
    for link in &mut sheet.hyperlinks {
        if let Some(id) = link.target.clone() {
            if let Some(rel) = rels.iter().find(|rel| rel.id == id && rel.kind == NS_REL_HYPER) {
                link.target = Some(rel.target.clone());
            } else if rels.iter().any(|rel| rel.id == id) {
                link.target = rels.iter().find(|rel| rel.id == id).map(|rel| rel.target.clone());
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
    for rel in rels {
        if rel.kind.ends_with("/chart") {
            push_unique(&mut sheet.unsupported, "图表");
        }
        if rel.kind.ends_with("/image") || rel.kind.ends_with("/drawing") {
            let path = resolve_target(sheet_path, &rel.target);
            if let Some(bytes) = parts.get(&path) {
                if let Ok(xml) = to_text(bytes) {
                    let lower = xml.to_ascii_lowercase();
                    if lower.contains("chart") {
                        push_unique(&mut sheet.unsupported, "图表");
                    }
                    if lower.contains("blip") || lower.contains(":pic") || lower.contains("<pic") {
                        push_unique(&mut sheet.unsupported, "图片");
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
    }
    // A drawing element without a classified payload still cannot be split faithfully.
    if sheet.unsupported.iter().any(|item| item == "图片") && rels.iter().any(|rel| rel.kind.ends_with("/chart")) {
        push_unique(&mut sheet.unsupported, "图表");
    }
}

fn parse_comments(sheet: &mut Sheet, xml: &str) {
    let Ok(doc) = roxmltree::Document::parse(xml) else {
        return;
    };
    for author in doc.descendants().filter(|node| node.is_element() && node.tag_name().name() == "author") {
        sheet.authors.push(author.text().unwrap_or("").to_string());
    }
    for comment in doc.descendants().filter(|node| node.is_element() && node.tag_name().name() == "comment") {
        let Some(refer) = comment.attribute("ref") else { continue };
        let Some((row, col, _, _)) = range_bounds(refer) else { continue };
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

    #[test]
    fn split_keeps_style_index_and_rewrites_formula() {
        let book = sample_book();
        let sheet = book.sheet(None).unwrap();
        assert_eq!(book.cell_value(sheet, 2, 1).group_text().as_deref(), Some("财务科"));
        match book.cell_value(sheet, 2, 2) {
            ExcelValue::Date(date) => assert_eq!((date.year, date.month, date.day), (2026, 9, 25)),
            other => panic!("expected a date, got {other:?}"),
        }
        let (bytes, _) = build_one_file(&book, sheet, &[2, 4], 1, 1, false, "out.xlsx").unwrap();
        let out = load_bytes(&bytes).unwrap();
        let out_sheet = out.sheet(Some("分配")).unwrap();
        assert_eq!(out.cell_value(out_sheet, 2, 1).group_text().as_deref(), Some("财务科"));
        assert_eq!(out.cell_value(out_sheet, 3, 1).group_text().as_deref(), Some("财务科"));
        assert!(matches!(out.cell_value(out_sheet, 3, 2), ExcelValue::Formula(text) if text.contains("B2")));
        assert!(matches!(out.cell_value(out_sheet, 4, 2), ExcelValue::Formula(text) if text.contains("B2:B3")));
        let cell = out_sheet.cells.get(&(2, 2)).unwrap();
        assert_eq!(cell.style, Some(1));
        assert!(out_sheet.rows.get(&2).unwrap().contains("ht=\"22\""));
        assert!(out_sheet.cols_raw.as_ref().unwrap().contains("width=\"26\""));
        assert!(String::from_utf8(out.styles_xml.clone()).unwrap().contains("宋体"));
    }
}
