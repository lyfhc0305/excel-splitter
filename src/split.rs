//! Group a sheet and publish one xlsx per group, or one workbook with one sheet per group.
//! The batch is written to a temporary directory and published only after every file has
//! been saved, so cancellation or a write error does not leave a partial result.

use crate::error::{Error, Result};
use crate::group::{assemble_groups, select_groups, validate_parameters, Groups};
use crate::names::{plan_file_names, safe_file_name, unique_name, DEFAULT_NAME_TEMPLATE};
use crate::xlsx::{build_combined_file, build_one_file_with_index, index_sheet, Book, Sheet};
use std::collections::HashSet;
use std::fs::{self, OpenOptions};
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};

type StepCallback<'a> = dyn FnMut(u32, u32, Option<&str>) + 'a;

#[derive(Clone, Debug)]
pub struct SplitRequest {
    pub input: PathBuf,
    pub sheet: Option<String>,
    pub by_columns: bool,
    pub leading: u32,
    pub key: u32,
    pub trailing: u32,
    pub output_dir: Option<PathBuf>,
    pub groups: Option<Vec<String>>,
    pub name_template: Option<String>,
    pub single_workbook: bool,
}

pub struct SplitOutput {
    pub files: Vec<PathBuf>,
    pub warnings: Vec<String>,
    pub sheet_titles: Vec<String>,
}

pub fn load_for_split(path: &Path) -> Result<Book> {
    if !path.is_file() {
        return Err(Error::msg(format!("找不到输入文件：{}", path.display())));
    }
    let suffix = path
        .extension()
        .and_then(|ext| ext.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();
    match suffix.as_str() {
        "xlsx" | "xlsm" | "xltx" | "xltm" => crate::xlsx::load_path(path),
        "et" => {
            let bytes = fs::read(path)?;
            if bytes.starts_with(b"PK") {
                crate::xlsx::load_bytes(&bytes)
            } else {
                load_converted(path)
            }
        }
        "xls" => load_converted(path),
        other => Err(Error::msg(format!("暂不支持该文件格式：.{other}"))),
    }
}

fn load_converted(path: &Path) -> Result<Book> {
    let converted = crate::convert::convert_to_xlsx(path)?;
    crate::xlsx::load_path(converted.path())
}

pub fn collect_sheet_groups(
    book: &Book,
    sheet: &Sheet,
    leading: u32,
    key: u32,
    trailing: u32,
    by_columns: bool,
) -> Result<Groups> {
    let max_size = if by_columns {
        sheet.max_col
    } else {
        sheet.max_row
    };
    let max_key = if by_columns {
        sheet.max_row
    } else {
        sheet.max_col
    };
    validate_parameters(
        max_size,
        max_key,
        i64::from(leading),
        i64::from(key),
        i64::from(trailing),
        by_columns,
    )?;
    sheet.check_array_keys(leading + 1, max_size - trailing, key, by_columns)?;
    let mut entries = Vec::new();
    for index in (leading + 1)..=(max_size - trailing) {
        let (row, col) = if by_columns {
            (key, index)
        } else {
            (index, key)
        };
        let (anchor_row, anchor_col) = sheet.resolve_merge(row, col);
        let coordinate = format!("{}{anchor_row}", crate::refs::column_letter(anchor_col));
        let value = book.cell_value(sheet, row, col);
        if matches!(
            value,
            crate::dates::ExcelValue::Formula(_) | crate::dates::ExcelValue::Error(_)
        ) {
            return Err(Error::msg(format!(
                "分组关键单元格 {coordinate} 包含公式或错误值，请先将关键字转换为有效的固定值。"
            )));
        }
        entries.push((value.group_text(), index));
    }
    Ok(assemble_groups(entries))
}

pub fn list_only(book: &Book, request: &SplitRequest) -> Result<(String, Vec<(String, usize)>)> {
    let sheet = book.sheet(request.sheet.as_deref())?;
    let groups = collect_sheet_groups(
        book,
        sheet,
        request.leading,
        request.key,
        request.trailing,
        request.by_columns,
    )?;
    Ok((
        sheet.name.clone(),
        groups
            .items
            .iter()
            .map(|(name, indexes)| (name.clone(), indexes.len()))
            .collect(),
    ))
}

pub fn split_book(
    book: &Book,
    request: &SplitRequest,
    mut progress: Option<&mut StepCallback<'_>>,
    cancel: Option<&AtomicBool>,
) -> Result<SplitOutput> {
    let sheet = book.sheet(request.sheet.as_deref())?;
    book.feature_error(sheet)?;
    let groups = collect_sheet_groups(
        book,
        sheet,
        request.leading,
        request.key,
        request.trailing,
        request.by_columns,
    )?;
    let groups = select_groups(&groups, request.groups.as_deref())?;
    let template = request
        .name_template
        .as_deref()
        .unwrap_or(DEFAULT_NAME_TEMPLATE);
    if !request.single_workbook {
        crate::names::validate_name_template(template)?;
    }
    let destination = request.output_dir.clone().unwrap_or_else(|| {
        request
            .input
            .parent()
            .unwrap_or(Path::new("."))
            .join("split_output")
    });
    fs::create_dir_all(&destination)?;
    let mut reserved = reserved_names(&destination, &request.input)?;
    let total = groups.len() as u32;
    let staging = destination.join(format!(".split-{}", unique_suffix()));
    fs::create_dir(&staging)?;
    let _guard = DirGuard(staging.clone());
    let mut staged = Vec::new();
    let mut warnings = Vec::new();
    let mut sheet_titles = Vec::new();

    if request.single_workbook {
        let stem = format!(
            "{}_拆分",
            safe_file_name(
                request
                    .input
                    .file_stem()
                    .and_then(|stem| stem.to_str())
                    .unwrap_or("未命名"),
                80
            )
        );
        let file_name = unique_name(&stem, &mut reserved, ".xlsx");
        let mut on_group = |done: u32, group_total: u32, group_name: &str| {
            step(&mut progress, cancel, done, group_total, Some(group_name))
        };
        let (bytes, group_warnings, titles) = build_combined_file(
            book,
            sheet,
            &groups.items,
            request.leading,
            request.trailing,
            request.by_columns,
            &file_name,
            Some(&mut on_group),
        )?;
        warnings = group_warnings;
        sheet_titles = titles;
        let temp = staging.join("0.xlsx");
        fs::write(&temp, bytes)?;
        step(&mut progress, cancel, total, total, None)?;
        staged.push((temp, destination.join(file_name)));
    } else {
        let sheet_index = index_sheet(sheet, request.by_columns);
        let names = plan_file_names(
            template,
            request
                .input
                .file_stem()
                .and_then(|stem| stem.to_str())
                .unwrap_or("未命名"),
            &sheet.name,
            &groups.names(),
            reserved.iter().cloned(),
        )?;
        for (index, ((group_name, indexes), file_name)) in
            groups.items.iter().zip(names.iter()).enumerate()
        {
            step(&mut progress, cancel, index as u32, total, Some(group_name))?;
            let (bytes, group_warnings) = build_one_file_with_index(
                book,
                sheet,
                &sheet_index,
                indexes,
                request.leading,
                request.trailing,
                request.by_columns,
                file_name,
            )?;
            warnings.extend(group_warnings);
            let temp = staging.join(format!("{index}.xlsx"));
            fs::write(&temp, bytes)?;
            staged.push((temp, destination.join(file_name)));
        }
        step(&mut progress, cancel, total, total, None)?;
    }

    let files = publish(&staged, cancel)?;
    Ok(SplitOutput {
        files,
        warnings,
        sheet_titles,
    })
}

pub fn reserved_names(destination: &Path, input: &Path) -> Result<HashSet<String>> {
    let mut reserved = HashSet::new();
    if destination.is_dir() {
        for entry in fs::read_dir(destination)? {
            let entry = entry?;
            reserved.insert(entry.file_name().to_string_lossy().to_lowercase());
        }
    }
    if let Some(name) = input.file_name() {
        reserved.insert(name.to_string_lossy().to_lowercase());
    }
    Ok(reserved)
}

fn step(
    progress: &mut Option<&mut StepCallback<'_>>,
    cancel: Option<&AtomicBool>,
    done: u32,
    total: u32,
    name: Option<&str>,
) -> Result<()> {
    check_cancelled(cancel)?;
    if let Some(callback) = progress.as_mut() {
        callback(done, total, name);
    }
    Ok(())
}

fn check_cancelled(cancel: Option<&AtomicBool>) -> Result<()> {
    if cancel.is_some_and(|flag| flag.load(Ordering::Relaxed)) {
        return Err(Error::Cancelled);
    }
    Ok(())
}

fn publish(staged: &[(PathBuf, PathBuf)], cancel: Option<&AtomicBool>) -> Result<Vec<PathBuf>> {
    let mut created = Vec::new();
    let result = (|| -> Result<Vec<PathBuf>> {
        let mut buffer = vec![0u8; 128 * 1024];
        for (temp, path) in staged {
            check_cancelled(cancel)?;
            let mut input = fs::File::open(temp)?;
            let mut output = OpenOptions::new().write(true).create_new(true).open(path)?;
            created.push(path.clone());
            loop {
                check_cancelled(cancel)?;
                let count = input.read(&mut buffer)?;
                if count == 0 {
                    break;
                }
                output.write_all(&buffer[..count])?;
            }
            output.flush()?;
            output.sync_all()?;
        }
        check_cancelled(cancel)?;
        Ok(created.clone())
    })();
    if result.is_err() {
        for path in &created {
            let _ = fs::remove_file(path);
        }
    }
    result
}

fn unique_suffix() -> u128 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|duration| duration.as_nanos())
        .unwrap_or(0)
}

struct DirGuard(PathBuf);

impl Drop for DirGuard {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::atomic::AtomicBool;

    #[test]
    fn publish_rolls_back_when_the_second_file_cannot_be_created() {
        let dir = std::env::temp_dir().join(format!("excel-splitter-publish-{}", unique_suffix()));
        fs::create_dir_all(&dir).unwrap();
        let keep = dir.join("keep.xlsx");
        fs::write(&keep, b"original").unwrap();
        let first = dir.join("first.xlsx");
        let blocking = dir.join("blocked");
        fs::create_dir_all(&blocking).unwrap();
        let temp_dir = dir.join("stage");
        fs::create_dir_all(&temp_dir).unwrap();
        let temp_a = temp_dir.join("a.xlsx");
        let temp_b = temp_dir.join("b.xlsx");
        fs::write(&temp_a, b"aaa").unwrap();
        fs::write(&temp_b, b"bbb").unwrap();
        let err = publish(&[(temp_a, first.clone()), (temp_b, blocking)], None).unwrap_err();
        assert!(!err.to_string().is_empty());
        assert!(!first.exists());
        assert_eq!(fs::read(&keep).unwrap(), b"original");
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn cancel_is_reported_before_a_later_group() {
        let flag = AtomicBool::new(false);
        let mut seen = Vec::new();
        let mut progress = |done, total, name: Option<&str>| {
            seen.push((done, total, name.map(str::to_string)));
            if done == 1 {
                flag.store(true, Ordering::Relaxed);
            }
        };
        let mut slot: Option<&mut StepCallback<'_>> = Some(&mut progress);
        step(&mut slot, Some(&flag), 0, 2, Some("甲")).unwrap();
        step(&mut slot, Some(&flag), 1, 2, Some("乙")).unwrap();
        let err = step(&mut slot, Some(&flag), 2, 2, Some("丙")).unwrap_err();
        assert!(err.is_cancelled());
        assert_eq!(seen.len(), 2);
    }

    #[test]
    fn combined_workbook_reports_progress_and_honors_cancel() {
        let dir = std::env::temp_dir().join(format!("excel-splitter-combined-{}", unique_suffix()));
        fs::create_dir_all(&dir).unwrap();
        let _guard = DirGuard(dir.clone());
        let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>"#;
        let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>组</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>甲</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>乙</t></is></c></row><row r="4"><c r="A4" t="inlineStr"><is><t>丙</t></is></c></row></sheetData></worksheet>"#;
        let wb = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
        let mut cursor = std::io::Cursor::new(Vec::new());
        {
            let mut z = zip::ZipWriter::new(&mut cursor);
            let opt = zip::write::SimpleFileOptions::default();
            for (name, data) in [
                ("[Content_Types].xml", "<Types/>"),
                (
                    "_rels/.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
                ),
                ("xl/workbook.xml", wb),
                (
                    "xl/_rels/workbook.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
                ),
                ("xl/styles.xml", styles),
                ("xl/worksheets/sheet1.xml", sheet),
            ] {
                z.start_file(name, opt).unwrap();
                z.write_all(data.as_bytes()).unwrap();
            }
            z.finish().unwrap();
        }
        let book = crate::xlsx::load_bytes(&cursor.into_inner()).unwrap();
        let req = SplitRequest {
            input: dir.join("in.xlsx"),
            sheet: None,
            by_columns: false,
            leading: 1,
            key: 1,
            trailing: 0,
            output_dir: Some(dir.join("out")),
            groups: None,
            name_template: None,
            single_workbook: true,
        };
        let cancel = AtomicBool::new(false);
        let mut seen = Vec::new();
        let mut cb = |done: u32, total: u32, name: Option<&str>| {
            seen.push((done, total, name.map(str::to_string)));
            if done == 1 {
                cancel.store(true, Ordering::Relaxed);
            }
        };
        let err = split_book(&book, &req, Some(&mut cb), Some(&cancel))
            .err()
            .unwrap();
        assert!(err.is_cancelled());
        assert_eq!(seen.len(), 2);
        assert_eq!(seen[0].2.as_deref(), Some("甲"));
        assert_eq!(seen[1].2.as_deref(), Some("乙"));

        // The final callback announces publication. The cancel button is still live.
        for single_workbook in [false, true] {
            let req = SplitRequest {
                single_workbook,
                ..req.clone()
            };
            let cancel = AtomicBool::new(false);
            let mut cb = |done: u32, total: u32, name: Option<&str>| {
                if done == total && name.is_none() {
                    cancel.store(true, Ordering::Relaxed);
                }
            };
            let err = split_book(&book, &req, Some(&mut cb), Some(&cancel))
                .err()
                .unwrap();
            assert!(err.is_cancelled());
            assert_eq!(fs::read_dir(dir.join("out")).unwrap().count(), 0);
        }
    }
}
