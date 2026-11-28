//! Group a sheet and publish one xlsx per group, or one workbook with one sheet per group.
//! The batch is written to a temporary directory and published only after every file has
//! been saved, so cancellation or a write error does not leave a partial result.

use crate::error::{Error, Result};
use crate::group::{assemble_groups, select_groups, validate_parameters, Groups};
use crate::names::{plan_file_names, safe_file_name, unique_name, DEFAULT_NAME_TEMPLATE};
use crate::xlsx::{build_combined_file, build_one_file, Book, Sheet};
use std::collections::HashSet;
use std::fs::{self, OpenOptions};
use std::io::Write;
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
    let book = crate::xlsx::load_path(&converted);
    let _ = fs::remove_file(&converted);
    book
}

pub fn collect_sheet_groups(
    book: &Book,
    sheet: &Sheet,
    leading: u32,
    key: u32,
    trailing: u32,
    by_columns: bool,
) -> Result<Groups> {
    let max_size = if by_columns { sheet.max_col } else { sheet.max_row };
    let max_key = if by_columns { sheet.max_row } else { sheet.max_col };
    validate_parameters(
        max_size,
        max_key,
        i64::from(leading),
        i64::from(key),
        i64::from(trailing),
        by_columns,
    )?;
    let mut entries = Vec::new();
    for index in (leading + 1)..=(max_size - trailing) {
        let (row, col) = if by_columns { (key, index) } else { (index, key) };
        let (anchor_row, anchor_col) = sheet.resolve_merge(row, col);
        let coordinate = format!("{}{anchor_row}", crate::refs::column_letter(anchor_col));
        let value = book.cell_value(sheet, row, col);
        if matches!(value, crate::dates::ExcelValue::Formula(_) | crate::dates::ExcelValue::Error(_)) {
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
    let template = request.name_template.as_deref().unwrap_or(DEFAULT_NAME_TEMPLATE);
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
    fs::create_dir_all(&staging)?;
    let _guard = DirGuard(staging.clone());
    let mut staged = Vec::new();
    let mut warnings = Vec::new();
    let mut sheet_titles = Vec::new();

    if request.single_workbook {
        let stem = format!(
            "{}_拆分",
            safe_file_name(
                request.input.file_stem().and_then(|stem| stem.to_str()).unwrap_or("未命名"),
                80
            )
        );
        let file_name = unique_name(&stem, &mut reserved, ".xlsx");
        for (index, (group_name, _)) in groups.items.iter().enumerate() {
            step(&mut progress, cancel, index as u32, total, Some(group_name))?;
        }
        let (bytes, group_warnings, titles) = build_combined_file(
            book,
            sheet,
            &groups.items,
            request.leading,
            request.trailing,
            request.by_columns,
            &file_name,
        )?;
        warnings = group_warnings;
        sheet_titles = titles;
        let temp = staging.join("0.xlsx");
        fs::write(&temp, bytes)?;
        step(&mut progress, cancel, total, total, None)?;
        staged.push((temp, destination.join(file_name)));
    } else {
        let names = plan_file_names(
            template,
            request.input.file_stem().and_then(|stem| stem.to_str()).unwrap_or("未命名"),
            &sheet.name,
            &groups.names(),
            reserved.iter().cloned(),
        )?;
        for (index, ((group_name, indexes), file_name)) in groups.items.iter().zip(names.iter()).enumerate() {
            step(&mut progress, cancel, index as u32, total, Some(group_name))?;
            let (bytes, group_warnings) = build_one_file(
                book,
                sheet,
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

    let files = publish(&staged)?;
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
    if cancel.is_some_and(|flag| flag.load(Ordering::Relaxed)) {
        return Err(Error::Cancelled);
    }
    if let Some(callback) = progress.as_mut() {
        callback(done, total, name);
    }
    Ok(())
}

fn publish(staged: &[(PathBuf, PathBuf)]) -> Result<Vec<PathBuf>> {
    let mut created = Vec::new();
    let result = (|| -> Result<Vec<PathBuf>> {
        for (temp, path) in staged {
            let mut output = OpenOptions::new().write(true).create_new(true).open(path)?;
            created.push(path.clone());
            output.write_all(&fs::read(temp)?)?;
            output.flush()?;
            output.sync_all()?;
        }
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
        let err = publish(&[(temp_a, first.clone()), (temp_b, blocking)]).unwrap_err();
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
}
