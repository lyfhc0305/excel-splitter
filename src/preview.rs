//! The same bounded preview the Python interface shows: a window of rows and columns,
//! with gaps marked, plus the full list of groups the split will actually produce.

use crate::dates::ExcelValue;
use crate::error::Result;
use crate::group::Groups;
use crate::refs::column_letter;
use crate::split::collect_sheet_groups;
use crate::xlsx::{Book, Sheet};
use std::collections::HashMap;

pub const KEY_CHOICE_LIMIT: u32 = 300;

#[derive(Clone, Debug)]
pub struct PreviewRow {
    pub row_no: Option<u32>,
    pub gap: Option<u32>,
    pub kind: &'static str,
    pub values: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct PreviewMerge {
    pub row_start: usize,
    pub row_end: usize,
    pub col_start: usize,
    pub col_end: usize,
    pub text: String,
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
    pub merges: Vec<PreviewMerge>,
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
        book,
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
        book,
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
    book: &Book,
    sheet: &Sheet,
    preview_columns: Vec<u32>,
    column_headers: Vec<String>,
    key_column: Option<u32>,
    preview_rows: Vec<PreviewRow>,
    key_choices: Vec<(u32, String)>,
    groups: &Groups,
    data_count: u32,
) -> Preview {
    let merges = collect_preview_merges(book, sheet, &preview_rows, &preview_columns);
    Preview {
        sheet_title: sheet.name.clone(),
        max_row: sheet.max_row,
        max_column: sheet.max_col,
        key_position: key_column
            .and_then(|column| preview_columns.iter().position(|item| *item == column)),
        preview_columns,
        column_headers,
        preview_rows,
        merges,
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
                .map(|column| raw_cell_text(book, sheet, *row, *column))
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
    format_excel_value(&book.cell_value(sheet, row, column))
}

pub fn raw_cell_text(book: &Book, sheet: &Sheet, row: u32, column: u32) -> String {
    if sheet.is_merge_slave(row, column) {
        return String::new();
    }
    format_excel_value(&book.raw_cell_value(sheet, row, column))
}

fn format_excel_value(value: &ExcelValue) -> String {
    let text = match value {
        ExcelValue::Formula(text) => text.clone(),
        ExcelValue::Error(text) => text.clone(),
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

fn collect_preview_merges(
    book: &Book,
    sheet: &Sheet,
    preview_rows: &[PreviewRow],
    preview_columns: &[u32],
) -> Vec<PreviewMerge> {
    let mut out = Vec::new();
    for &(r1, c1, r2, c2) in sheet.merges() {
        if r1 == r2 && c1 == c2 {
            continue;
        }
        let row_runs = contiguous_row_runs(preview_rows, r1, r2);
        if row_runs.is_empty() {
            continue;
        }
        let col_runs = contiguous_col_runs(preview_columns, c1, c2);
        if col_runs.is_empty() {
            continue;
        }
        let text = cell_text(book, sheet, r1, c1);
        for &(row_start, row_end) in &row_runs {
            for &(col_start, col_end) in &col_runs {
                out.push(PreviewMerge {
                    row_start,
                    row_end,
                    col_start,
                    col_end,
                    text: text.clone(),
                });
            }
        }
    }
    out
}

fn contiguous_row_runs(preview_rows: &[PreviewRow], r1: u32, r2: u32) -> Vec<(usize, usize)> {
    let mut runs: Vec<(usize, usize)> = Vec::new();
    let mut current: Option<(usize, usize, u32)> = None;
    for (idx, row) in preview_rows.iter().enumerate() {
        if let Some(row_no) = row.row_no {
            if r1 <= row_no && row_no <= r2 {
                match current {
                    Some((start, end, prev_no)) if idx == end + 1 && row_no == prev_no + 1 => {
                        current = Some((start, idx, row_no));
                    }
                    Some((start, end, _)) => {
                        runs.push((start, end));
                        current = Some((idx, idx, row_no));
                    }
                    None => {
                        current = Some((idx, idx, row_no));
                    }
                }
                continue;
            }
        }
        if let Some((start, end, _)) = current.take() {
            runs.push((start, end));
        }
    }
    if let Some((start, end, _)) = current {
        runs.push((start, end));
    }
    runs
}

fn contiguous_col_runs(preview_columns: &[u32], c1: u32, c2: u32) -> Vec<(usize, usize)> {
    let mut runs: Vec<(usize, usize)> = Vec::new();
    let mut current: Option<(usize, usize, u32)> = None;
    for (idx, &col_no) in preview_columns.iter().enumerate() {
        if c1 <= col_no && col_no <= c2 {
            match current {
                Some((start, end, prev_no)) if idx == end + 1 && col_no == prev_no + 1 => {
                    current = Some((start, idx, col_no));
                }
                Some((start, end, _)) => {
                    runs.push((start, end));
                    current = Some((idx, idx, col_no));
                }
                None => {
                    current = Some((idx, idx, col_no));
                }
            }
        } else if let Some((start, end, _)) = current.take() {
            runs.push((start, end));
        }
    }
    if let Some((start, end, _)) = current {
        runs.push((start, end));
    }
    runs
}

/// Automatically detect how many leading rows belong to the table header (title rows,
/// blank/unit subtitle rows, merged multi-row column headers, and optional column-index rows).
pub fn detect_header_rows(book: &Book, sheet: &Sheet) -> u32 {
    let max_row = sheet.max_row;
    let max_col = sheet.max_col;
    if max_row <= 1 || max_col == 0 {
        return 0;
    }

    let scan_limit = max_row.min(25);
    let col_limit = max_col.min(60);
    let stats: Vec<RowStats> = (1..=scan_limit)
        .map(|row| analyze_row(book, sheet, row, col_limit))
        .collect();
    let get = |row: u32| &stats[(row - 1) as usize];

    let has_wider_non_data_below = |row: u32| -> bool {
        let cur = get(row);
        let end = (row + 4).min(scan_limit);
        for next in (row + 1)..=end {
            let st = get(next);
            if st.non_empty > cur.non_empty && !is_strong_data_row(st, max_col, false) {
                return true;
            }
        }
        false
    };

    let is_meta_row = |row: u32| -> bool {
        let st = get(row);
        row <= 4 && st.non_empty <= 2 && has_wider_non_data_below(row)
    };

    let row_is_strong_data =
        |row: u32| -> bool { is_strong_data_row(get(row), max_col, is_meta_row(row)) };

    // If row 1 itself is already numeric/formula data with no merges starting on row 1, assume no header.
    if row_is_strong_data(1) && !sheet.merges().iter().any(|&(r1, _, _, _)| r1 == 1) {
        return 0;
    }

    // Phase 1: Skip leading blank, title banner, and top metadata/unit rows.
    let mut header_start = 1u32;
    while header_start < scan_limit {
        let st = get(header_start);
        if st.non_empty == 0 {
            header_start += 1;
            continue;
        }
        let title_like = max_col >= 2
            && (st.has_wide_hmerge || (st.non_empty <= 2 && !row_is_strong_data(header_start)))
            && has_wider_non_data_below(header_start);
        if title_like {
            let jump_to = sheet
                .merges()
                .iter()
                .filter(|&&(r1, _, r2, _)| r1 == header_start && r2 < scan_limit)
                .map(|&(_, _, r2, _)| r2)
                .max()
                .unwrap_or(header_start);
            header_start = jump_to + 1;
            continue;
        }
        break;
    }

    // Phase 2: Expand header_end through merged multi-row headers, sub-headers, and column-index rows.
    let mut header_end = header_start;
    while header_end < scan_limit {
        // 1. Any merge starting inside header_start..=header_end pulls header_end down to its bottom row.
        let merge_reach = sheet
            .merges()
            .iter()
            .filter(|&&(r1, _, r2, _)| {
                header_start <= r1 && r1 <= header_end && r2 > header_end && r2 < max_row
            })
            .map(|&(_, _, r2, _)| r2)
            .max()
            .unwrap_or(header_end);
        if merge_reach > header_end {
            header_end = merge_reach.min(scan_limit);
            continue;
        }

        let next = header_end + 1;
        if next >= max_row {
            break;
        }
        let next_st = get(next);
        if next_st.non_empty == 0 {
            break;
        }
        if next_st.is_col_index_row {
            header_end = next;
            continue;
        }
        if next_st.has_hmerge && !row_is_strong_data(next) {
            header_end = next;
            continue;
        }
        if row_is_strong_data(next) {
            break;
        }

        // Unmerged all-text sub-header / unit row directly above numeric data:
        if next < scan_limit && row_is_strong_data(next + 1) {
            let cur_st = get(header_end);
            let data_st = get(next + 1);
            let same_header_style = cur_st.dominant_style.is_some_and(|style| style != 0)
                && data_st.dominant_style.is_some()
                && next_st.dominant_style == cur_st.dominant_style
                && next_st.dominant_style != data_st.dominant_style;
            if next_st.is_unit_row || same_header_style {
                header_end = next;
                continue;
            }
        }
        break;
    }

    header_end.min(max_row.saturating_sub(1))
}

struct RowStats {
    non_empty: usize,
    text_count: usize,
    real_numeric_count: usize,
    year_count: usize,
    is_col_index_row: bool,
    is_unit_row: bool,
    has_hmerge: bool,
    has_wide_hmerge: bool,
    dominant_style: Option<u32>,
}

fn is_strong_data_row(st: &RowStats, max_col: u32, is_meta: bool) -> bool {
    if is_meta || st.is_col_index_row || st.non_empty == 0 {
        return false;
    }
    let min_cols = if max_col <= 1 { 1 } else { 2 };
    if st.non_empty < min_cols {
        return false;
    }
    if st.real_numeric_count >= 1 {
        return true;
    }
    // Single isolated 4-digit year alongside non-empty data without looking like a multi-year header row.
    st.year_count >= 1 && st.year_count == 1 && st.text_count == 0
}

fn analyze_row(book: &Book, sheet: &Sheet, row: u32, col_limit: u32) -> RowStats {
    let mut non_empty = 0usize;
    let mut text_count = 0usize;
    let mut real_numeric_count = 0usize;
    let mut year_count = 0usize;
    let mut small_seq_nums: Vec<u32> = Vec::new();
    let mut non_seq_numeric = 0usize;
    let mut unit_matches = 0usize;
    let mut style_counts: HashMap<u32, usize> = HashMap::new();

    for col in 1..=col_limit {
        if sheet.is_merge_slave(row, col) {
            continue;
        }
        let val = book.raw_cell_value(sheet, row, col);
        let empty = match &val {
            ExcelValue::Empty => true,
            ExcelValue::Text(s) => s.trim().is_empty(),
            _ => false,
        };
        if empty {
            continue;
        }
        non_empty += 1;
        // Unstyled cells participate in the vote, but the default style alone
        // is not evidence that a row should be copied to every group.
        *style_counts
            .entry(sheet.cell_style(row, col).unwrap_or(0))
            .or_insert(0) += 1;

        match val {
            ExcelValue::Number(v) => {
                if is_year_number(v) {
                    year_count += 1;
                } else if v.fract() == 0.0 && (1.0..=50.0).contains(&v) {
                    small_seq_nums.push(v as u32);
                    real_numeric_count += 1;
                } else {
                    non_seq_numeric += 1;
                    real_numeric_count += 1;
                }
            }
            ExcelValue::Date(_)
            | ExcelValue::DateTime(_, _)
            | ExcelValue::Time(_)
            | ExcelValue::Formula(_) => {
                non_seq_numeric += 1;
                real_numeric_count += 1;
            }
            ExcelValue::Bool(_) | ExcelValue::Error(_) => {
                non_seq_numeric += 1;
                real_numeric_count += 1;
            }
            ExcelValue::Text(s) => {
                let t = s.trim();
                if let Some(idx) = parse_col_index_token(t) {
                    small_seq_nums.push(idx);
                } else if looks_like_data_number(t) {
                    non_seq_numeric += 1;
                    real_numeric_count += 1;
                } else {
                    text_count += 1;
                    if is_unit_token(t) {
                        unit_matches += 1;
                    }
                }
            }
            ExcelValue::Empty => {}
        }
    }

    let is_col_index_row = small_seq_nums.len() >= 3
        && small_seq_nums[0] <= 2
        && small_seq_nums.windows(2).all(|w| w[1] == w[0] + 1)
        && non_seq_numeric == 0
        && text_count <= 2;

    let is_unit_row = non_empty >= 2
        && real_numeric_count == 0
        && unit_matches > 0
        && unit_matches * 2 >= non_empty;

    let mut has_hmerge = false;
    let mut has_wide_hmerge = false;
    for &(r1, c1, _, c2) in sheet.merges() {
        if r1 == row && c2 > c1 {
            has_hmerge = true;
            let span = c2 - c1 + 1;
            if span >= 3 && span * 2 >= col_limit {
                has_wide_hmerge = true;
            }
        }
    }

    // A tie has no winner. HashMap iteration order must never decide which
    // rows are treated as shared headers.
    let dominant_style = style_counts.values().max().and_then(|max| {
        let mut winners = style_counts.iter().filter(|(_, count)| *count == max);
        let (&style, _) = winners.next()?;
        winners.next().is_none().then_some(style)
    });

    RowStats {
        non_empty,
        text_count,
        real_numeric_count,
        year_count,
        is_col_index_row,
        is_unit_row,
        has_hmerge,
        has_wide_hmerge,
        dominant_style,
    }
}

fn is_year_number(v: f64) -> bool {
    v.fract() == 0.0 && (1990.0..=2099.0).contains(&v)
}

fn parse_col_index_token(s: &str) -> Option<u32> {
    let trimmed = s
        .trim()
        .trim_start_matches(['(', '（', '['])
        .trim_end_matches([')', '）', ']']);
    if let Ok(n) = trimmed.parse::<u32>() {
        if (1..=50).contains(&n) {
            return Some(n);
        }
    }
    // Circled digits ①..⑳
    let mut chars = s.trim().chars();
    if let (Some(ch), None) = (chars.next(), chars.next()) {
        let cp = ch as u32;
        if (0x2460..=0x2473).contains(&cp) {
            return Some(cp - 0x2460 + 1);
        }
    }
    None
}

fn looks_like_data_number(s: &str) -> bool {
    let cleaned = s
        .trim()
        .trim_start_matches(['¥', '￥', '$', '+', '-'])
        .trim_end_matches(['%', '‰']);
    if cleaned.is_empty() {
        return false;
    }
    // Long pure digit code (e.g. administrative division code 411621000)
    if cleaned.len() >= 5 && cleaned.bytes().all(|b| b.is_ascii_digit()) {
        return true;
    }
    // Decimal or comma-grouped number (e.g. 144,372.98 or 12.5)
    let no_comma: String = cleaned.chars().filter(|&c| c != ',').collect();
    if no_comma.parse::<f64>().is_ok() {
        if let Ok(n) = no_comma.parse::<u32>() {
            // Avoid treating 4-digit year string like "2026" as numeric data.
            if (1990..=2099).contains(&n) {
                return false;
            }
        }
        return true;
    }
    // ISO-like date string: YYYY-MM-DD or YYYY/MM/DD
    let bytes = cleaned.as_bytes();
    bytes.len() == 10
        && bytes[0..4].iter().all(|b| b.is_ascii_digit())
        && (bytes[4] == b'-' || bytes[4] == b'/')
        && bytes[5..7].iter().all(|b| b.is_ascii_digit())
        && bytes[7] == bytes[4]
        && bytes[8..10].iter().all(|b| b.is_ascii_digit())
}

fn is_unit_token(s: &str) -> bool {
    matches!(
        s.trim(),
        "元" | "万元"
            | "亿元"
            | "千元"
            | "%"
            | "‰"
            | "人"
            | "人次"
            | "个"
            | "户"
            | "家"
            | "套"
            | "辆"
            | "亩"
            | "平方米"
            | "吨"
            | "比例"
            | "占比"
            | "增幅"
            | "单位"
    )
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;
    use crate::xlsx::load_bytes;
    use std::io::Write;
    use zip::write::SimpleFileOptions;
    use zip::ZipWriter;

    pub(crate) fn minimal_xlsx_bytes(sheet_xml: &str) -> Vec<u8> {
        let mut buf = std::io::Cursor::new(Vec::new());
        {
            let mut zip = ZipWriter::new(&mut buf);
            let opts = SimpleFileOptions::default();
            zip.start_file("[Content_Types].xml", opts).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#).unwrap();
            zip.start_file("_rels/.rels", opts).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#).unwrap();
            zip.start_file("xl/workbook.xml", opts).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#).unwrap();
            zip.start_file("xl/_rels/workbook.xml.rels", opts).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#).unwrap();
            zip.start_file("xl/worksheets/sheet1.xml", opts).unwrap();
            zip.write_all(sheet_xml.as_bytes()).unwrap();
            zip.finish().unwrap();
        }
        buf.into_inner()
    }

    fn build_minimal_xlsx(sheet_xml: &str) -> Book {
        load_bytes(&minimal_xlsx_bytes(sheet_xml)).unwrap()
    }

    #[test]
    fn detect_header_rows_matches_complex_fiscal_merged_header() {
        // Mirrors the user's fiscal table:
        // Row 1: merged title A1:E1
        // Row 2: blank
        // Rows 3..6: multi-level merged headers (A3:A6, B3:B6, C3:C6, D3:E3, D4:E4, D5:D6, E5:E6)
        // Row 7: first data row (411621000, 扶沟县, 144372.9845, 135257)
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>"保工资"支出预算审核情况表</t></is></c></row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>地区</t></is></c>
      <c r="B3" t="inlineStr"><is><t>区划编码</t></is></c>
      <c r="C3" t="inlineStr"><is><t>区划名称</t></is></c>
      <c r="D3" t="inlineStr"><is><t>同比增长合理性</t></is></c>
    </row>
    <row r="4"><c r="D4" t="inlineStr"><is><t>2027年预算</t></is></c></row>
    <row r="5">
      <c r="D5" t="inlineStr"><is><t>小计</t></is></c>
      <c r="E5" t="inlineStr"><is><t>提取标准</t></is></c>
    </row>
    <row r="7">
      <c r="B7" t="inlineStr"><is><t>411621000</t></is></c>
      <c r="C7" t="inlineStr"><is><t>扶沟县</t></is></c>
      <c r="D7"><v>144372.9845</v></c>
      <c r="E7"><v>135257</v></c>
    </row>
  </sheetData>
  <mergeCells count="7">
    <mergeCell ref="A1:E1"/>
    <mergeCell ref="A3:A6"/>
    <mergeCell ref="B3:B6"/>
    <mergeCell ref="C3:C6"/>
    <mergeCell ref="D3:E3"/>
    <mergeCell ref="D4:E4"/>
    <mergeCell ref="D5:D6"/>
    <mergeCell ref="E5:E6"/>
  </mergeCells>
</worksheet>"#;
        let book = build_minimal_xlsx(xml);
        let sheet = book.sheet(None).unwrap();
        assert_eq!(detect_header_rows(&book, sheet), 6);

        // Preview should emit true merge spans and not duplicate merged text into slave cells.
        let prev = preview_sheet(&book, sheet, 6, 2, 0, false).unwrap();
        assert_eq!(
            prev.preview_rows[0].values[0],
            "\"保工资\"支出预算审核情况表"
        );
        assert_eq!(prev.preview_rows[0].values[1], "");
        assert_eq!(prev.preview_rows[2].values[0], "地区");
        assert_eq!(prev.preview_rows[3].values[0], "");
        assert!(prev.merges.iter().any(|m| {
            m.row_start == 0
                && m.row_end == 0
                && m.col_start == 0
                && m.col_end == 4
                && m.text == "\"保工资\"支出预算审核情况表"
        }));
        assert!(prev.merges.iter().any(|m| {
            m.row_start == 2
                && m.row_end == 5
                && m.col_start == 1
                && m.col_end == 1
                && m.text == "区划编码"
        }));
    }

    #[test]
    fn tied_styles_do_not_turn_group_data_into_a_shared_header() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData>
            <row r="1"><c r="A1" s="1" t="str"><v>部门</v></c><c r="B1" s="1" t="str"><v>金额</v></c></row>
            <row r="2"><c r="A2" s="1" t="str"><v>甲</v></c><c r="B2" s="2" t="str"><v>暂缺</v></c></row>
            <row r="3"><c r="A3" t="str"><v>乙</v></c><c r="B3"><v>200</v></c></row>
          </sheetData>
        </worksheet>"#;
        for data in [xml.to_owned(), xml.replace(r#" s="2""#, "")] {
            let book = build_minimal_xlsx(&data);
            let sheet = book.sheet(None).unwrap();
            assert_eq!(analyze_row(&book, sheet, 2, 2).dominant_style, None);
            let header = detect_header_rows(&book, sheet);
            assert_eq!(header, 1);
            let groups = collect_sheet_groups(&book, sheet, header, 1, 0, false).unwrap();
            assert_eq!(groups.names(), ["甲", "乙"]);
        }
    }

    #[test]
    fn detect_header_rows_handles_simple_and_col_index_tables() {
        let simple = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>部门</t></is></c>
      <c r="B1" t="inlineStr"><is><t>金额</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>财政</t></is></c>
      <c r="B2"><v>100</v></c>
    </row>
  </sheetData>
</worksheet>"#;
        let book = build_minimal_xlsx(simple);
        assert_eq!(detect_header_rows(&book, book.sheet(None).unwrap()), 1);

        let with_index = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>汇总表</t></is></c></row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>地区</t></is></c>
      <c r="B2" t="inlineStr"><is><t>预算</t></is></c>
      <c r="C2" t="inlineStr"><is><t>执行</t></is></c>
      <c r="D2" t="inlineStr"><is><t>进度</t></is></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>栏次</t></is></c>
      <c r="B3"><v>1</v></c>
      <c r="C3"><v>2</v></c>
      <c r="D3"><v>3</v></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>郑州</t></is></c>
      <c r="B4"><v>5000</v></c>
      <c r="C4"><v>4200</v></c>
      <c r="D4"><v>0.84</v></c>
    </row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>
</worksheet>"#;
        let book2 = build_minimal_xlsx(with_index);
        assert_eq!(detect_header_rows(&book2, book2.sheet(None).unwrap()), 3);
    }
}
