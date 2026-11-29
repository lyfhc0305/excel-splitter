//! The same bounded preview the Python interface shows: a window of rows and columns,
//! with gaps marked, plus the full list of groups the split will actually produce.

use crate::error::Result;
use crate::group::Groups;
use crate::refs::column_letter;
use crate::split::collect_sheet_groups;
use crate::xlsx::{Book, Sheet};

pub const KEY_CHOICE_LIMIT: u32 = 300;

#[derive(Clone, Debug)]
pub struct PreviewRow {
    pub row_no: Option<u32>,
    pub gap: Option<u32>,
    pub kind: &'static str,
    pub values: Vec<String>,
}

#[derive(Clone, Debug)]
pub struct Preview {
    pub sheet_title: String,
    pub max_row: u32,
    pub max_column: u32,
    pub preview_columns: Vec<u32>,
    pub column_headers: Vec<String>,
    pub key_position: Option<usize>,
    pub preview_rows: Vec<PreviewRow>,
    pub key_choices: Vec<(u32, String)>,
    pub split_objects: Vec<(String, usize)>,
    pub blank_group: Option<String>,
    pub data_count: u32,
}

pub fn preview_sheet(
    book: &Book,
    sheet: &Sheet,
    leading: u32,
    key: u32,
    trailing: u32,
    by_columns: bool,
) -> Result<Preview> {
    let groups = collect_sheet_groups(book, sheet, leading, key, trailing, by_columns)?;
    if by_columns {
        Ok(preview_by_row(book, sheet, leading, key, trailing, &groups))
    } else {
        Ok(preview_by_column(
            book, sheet, leading, key, trailing, &groups,
        ))
    }
}

fn preview_by_column(
    book: &Book,
    sheet: &Sheet,
    header_rows: u32,
    key_column: u32,
    footer_rows: u32,
    groups: &Groups,
) -> Preview {
    let max_row = sheet.max_row;
    let max_column = sheet.max_col;
    let data_end = max_row - footer_rows;
    let label_row = 1.max(max_row.min(header_rows));
    let preview_columns = preview_indices(max_column, &[Some(key_column)]);
    let column_headers = preview_columns
        .iter()
        .map(|column| {
            let mark = if *column == key_column { "★ " } else { "" };
            format!(
                "{mark}{}",
                column_label(*column, &cell_text(book, sheet, label_row, *column))
            )
        })
        .collect();
    let mut preview_rows = Vec::new();
    add_rows(
        &mut preview_rows,
        book,
        sheet,
        &sample_indices(1, header_rows, 6, 3),
        "header",
        &preview_columns,
        None,
    );
    add_rows(
        &mut preview_rows,
        book,
        sheet,
        &sample_indices(header_rows + 1, data_end, 20, 0),
        "data",
        &preview_columns,
        Some(data_end),
    );
    add_rows(
        &mut preview_rows,
        book,
        sheet,
        &sample_indices(data_end + 1, max_row, 3, 3),
        "footer",
        &preview_columns,
        None,
    );
    let mut choices: Vec<u32> = (1..=max_column.min(KEY_CHOICE_LIMIT)).collect();
    if !choices.contains(&key_column) {
        choices.push(key_column);
        choices.sort_unstable();
    }
    let key_choices = choices
        .into_iter()
        .map(|column| {
            (
                column,
                column_label(column, &cell_text(book, sheet, label_row, column)),
            )
        })
        .collect();
    finish(
        sheet,
        preview_columns,
        column_headers,
        Some(key_column),
        preview_rows,
        key_choices,
        groups,
        data_end - header_rows,
    )
}

fn preview_by_row(
    book: &Book,
    sheet: &Sheet,
    header_cols: u32,
    key_row: u32,
    footer_cols: u32,
    groups: &Groups,
) -> Preview {
    let max_row = sheet.max_row;
    let max_column = sheet.max_col;
    let footer_start = (footer_cols > 0).then_some(max_column - footer_cols + 1);
    let preview_columns = preview_indices(max_column, &[Some(header_cols), footer_start]);
    let column_headers = preview_columns
        .iter()
        .map(|column| {
            let fixed =
                *column <= header_cols || footer_start.is_some_and(|start| *column >= start);
            let suffix = if fixed { "（固定）" } else { "" };
            format!(
                "{}{suffix}",
                column_label(*column, &cell_text(book, sheet, key_row, *column))
            )
        })
        .collect();
    let mut rows: Vec<u32> = sample_indices(1, max_row, 25, 3);
    for row in key_row.saturating_sub(3)..=key_row.saturating_add(3).min(max_row) {
        if row >= 1 {
            rows.push(row);
        }
    }
    rows.sort_unstable();
    rows.dedup();
    let mut preview_rows = Vec::new();
    add_rows(
        &mut preview_rows,
        book,
        sheet,
        &rows,
        "data",
        &preview_columns,
        None,
    );
    for row in &mut preview_rows {
        if row.row_no == Some(key_row) {
            row.kind = "keyrow";
        }
    }
    let mut choice_rows: Vec<u32> = (1..=max_row.min(50)).collect();
    if !choice_rows.contains(&key_row) {
        choice_rows.push(key_row);
        choice_rows.sort_unstable();
    }
    let key_choices = choice_rows
        .into_iter()
        .map(|row| {
            let samples: Vec<String> = preview_columns
                .iter()
                .filter_map(|column| {
                    let text = cell_text(book, sheet, row, *column);
                    (!text.is_empty()).then_some(text)
                })
                .take(3)
                .collect();
            let label = if samples.is_empty() {
                format!("第 {row} 行（空行）")
            } else {
                format!("第 {row} 行 · {}", samples.join(" | "))
            };
            (row, label)
        })
        .collect();
    finish(
        sheet,
        preview_columns,
        column_headers,
        None,
        preview_rows,
        key_choices,
        groups,
        max_column - header_cols - footer_cols,
    )
}

#[allow(clippy::too_many_arguments)]
fn finish(
    sheet: &Sheet,
    preview_columns: Vec<u32>,
    column_headers: Vec<String>,
    key_column: Option<u32>,
    preview_rows: Vec<PreviewRow>,
    key_choices: Vec<(u32, String)>,
    groups: &Groups,
    data_count: u32,
) -> Preview {
    Preview {
        sheet_title: sheet.name.clone(),
        max_row: sheet.max_row,
        max_column: sheet.max_col,
        key_position: key_column
            .and_then(|column| preview_columns.iter().position(|item| *item == column)),
        preview_columns,
        column_headers,
        preview_rows,
        key_choices,
        split_objects: groups
            .items
            .iter()
            .map(|(name, indexes)| (name.clone(), indexes.len()))
            .collect(),
        blank_group: groups.blank.clone(),
        data_count,
    }
}

pub fn preview_indices(total: u32, focus: &[Option<u32>]) -> Vec<u32> {
    if total == 0 {
        return Vec::new();
    }
    let mut indices: Vec<u32> = (1..=total.min(20)).collect();
    let tail_start = total.saturating_sub(2).max(1);
    indices.extend(tail_start..=total);
    for value in focus.iter().flatten() {
        let start = value.saturating_sub(3).max(1);
        let end = value.saturating_add(4).min(total);
        if start <= end {
            indices.extend(start..=end);
        }
    }
    indices.sort_unstable();
    indices.dedup();
    indices
}

pub fn sample_indices(start: u32, end: u32, head: u32, tail: u32) -> Vec<u32> {
    if end < start || start == 0 {
        return Vec::new();
    }
    if end - start < head + tail {
        return (start..=end).collect();
    }
    let mut indices: Vec<u32> = (start..start + head).collect();
    indices.extend((end - tail + 1)..=end);
    indices
}

fn add_rows(
    rows: &mut Vec<PreviewRow>,
    book: &Book,
    sheet: &Sheet,
    indices: &[u32],
    kind: &'static str,
    columns: &[u32],
    section_end: Option<u32>,
) {
    let mut previous = None;
    for row in indices {
        if let Some(prev) = previous {
            if *row > prev + 1 {
                rows.push(gap(*row - prev - 1, columns.len()));
            }
        }
        rows.push(PreviewRow {
            row_no: Some(*row),
            gap: None,
            kind,
            values: columns
                .iter()
                .map(|column| cell_text(book, sheet, *row, *column))
                .collect(),
        });
        previous = Some(*row);
    }
    if let (Some(end), Some(prev)) = (section_end, previous) {
        if prev < end {
            rows.push(gap(end - prev, columns.len()));
        }
    }
}

fn gap(count: u32, width: usize) -> PreviewRow {
    let mut values = vec![String::new(); width.max(1)];
    values[0] = format!("省略 {count} 行");
    PreviewRow {
        row_no: None,
        gap: Some(count),
        kind: "gap",
        values,
    }
}

pub fn cell_text(book: &Book, sheet: &Sheet, row: u32, column: u32) -> String {
    let value = book.cell_value(sheet, row, column);
    let text = match &value {
        crate::dates::ExcelValue::Formula(text) => text.clone(),
        crate::dates::ExcelValue::Error(text) => text.clone(),
        other => other.group_text().unwrap_or_default(),
    };
    text.replace('\n', " ")
}

pub fn column_label(column: u32, text: &str) -> String {
    let letter = column_letter(column);
    if text.is_empty() {
        letter
    } else {
        format!("{letter} · {text}")
    }
}
