//! A1 formula adjustment.
//!
//! The tokenizer follows openpyxl's formula tokenizer closely enough that strings, function
//! names and operators are left untouched, while cell, row and column references move with
//! the rows or columns that the split keeps. A reference whose entire range was removed
//! becomes `#REF!` instead of silently pointing at another group.

use crate::error::{Error, Result};
use crate::refs::{
    column_index, column_letter, decode_sheet_token, parse_axis, parse_cell, quote_sheetname,
    same_sheet, AxisRef, CellRef,
};
use regex::Regex;
use std::collections::{BTreeMap, BTreeSet};
use std::sync::LazyLock;

static SN_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"^([0-9]+(\.[0-9]*)?|\.[0-9]+)[Ee]$").expect("sn"));

#[derive(Clone, Debug)]
pub struct Mapper {
    pub mapping: BTreeMap<u32, u32>,
    pub indices: Vec<u32>,
    pub by_columns: bool,
    pub sheet_name: Option<String>,
    pub target_name: Option<String>,
    pub names: BTreeSet<String>,
}

impl Mapper {
    pub fn new(included: &[u32], by_columns: bool, sheet_name: &str, target_name: &str) -> Self {
        let mapping = included
            .iter()
            .enumerate()
            .map(|(i, old)| (*old, i as u32 + 1))
            .collect::<BTreeMap<_, _>>();
        let indices = mapping.keys().copied().collect();
        Self {
            mapping,
            indices,
            by_columns,
            sheet_name: Some(sheet_name.to_string()),
            target_name: Some(target_name.to_string()),
            names: BTreeSet::new(),
        }
    }

    pub fn interval(&self, start: u32, end: u32) -> Option<(u32, u32)> {
        let (lo, hi, reversed) = if start <= end {
            (start, end, false)
        } else {
            (end, start, true)
        };
        let left = bisect_left(&self.indices, lo);
        let right = bisect_right(&self.indices, hi);
        if left == right {
            return None;
        }
        let a = self.mapping[&self.indices[left]];
        let b = self.mapping[&self.indices[right - 1]];
        Some(if reversed { (b, a) } else { (a, b) })
    }

    fn is_local_sheet(&self, text: &str) -> bool {
        let Some((sheet, _)) = split_bang(text) else {
            return true;
        };
        match &self.sheet_name {
            Some(name) => same_sheet(&decode_sheet_token(sheet), name),
            None => false,
        }
    }

    /// Remap a hyperlink into this sheet. Links to other sheets or files are kept verbatim:
    /// the split does not change them, and dropping them would lose the link.
    pub fn hyperlink(&mut self, text: &str) -> Result<String> {
        if !self.is_local_sheet(text) {
            return Ok(text.to_string());
        }
        self.reference(text)
    }

    pub fn reference(&mut self, original: &str) -> Result<String> {
        let mut prefix = String::new();
        let mut text = original.to_string();
        if let Some((sheet, rest)) = split_bang(original) {
            if !self.is_local_sheet(original) {
                return Err(Error::msg(format!(
                    "公式引用了其他工作表或外部文件：{sheet}!{rest}。请先将这类引用转换为值后拆分。"
                )));
            }
            let sheet_out = if self.target_name.is_some() && self.target_name != self.sheet_name {
                quote_sheetname(self.target_name.as_deref().unwrap_or(""))
            } else {
                sheet.to_string()
            };
            prefix = format!("{sheet_out}!");
            text = rest.to_string();
        }
        if text.starts_with('#') {
            return Ok(format!("{prefix}{text}"));
        }
        let parts: Vec<&str> = text.split(':').collect();
        if parts.len() <= 2 {
            if let Some(cells) = parts
                .iter()
                .map(|part| parse_cell(part))
                .collect::<Option<Vec<_>>>()
            {
                // Three letters past XFD, or a row past the grid, is a defined name.
                let out_of_grid = cells
                    .iter()
                    .any(|cell| column_index(&cell.col).is_none() || cell.row > 1_048_576);
                if out_of_grid {
                    if parts.len() == 1 {
                        self.names.insert(text.clone());
                    }
                    return Ok(format!("{prefix}{text}"));
                }
                return Ok(self.map_cells(&prefix, &cells));
            }
        }
        if parts.len() == 2 {
            if let Some(axes) = parts
                .iter()
                .map(|part| parse_axis(part))
                .collect::<Option<Vec<_>>>()
            {
                let cols = axes.iter().all(|axis| axis.is_col);
                let rows = axes.iter().all(|axis| !axis.is_col);
                if cols || rows {
                    if cols != self.by_columns {
                        return Ok(format!("{prefix}{text}"));
                    }
                    let values: Option<Vec<u32>> = axes
                        .iter()
                        .map(|axis| {
                            if axis.is_col {
                                column_index(&axis.text)
                            } else {
                                axis.text.parse().ok()
                            }
                        })
                        .collect();
                    let Some(values) = values else {
                        return Ok(format!("{prefix}{text}"));
                    };
                    let Some((a, b)) = self.interval(values[0], values[1]) else {
                        return Ok("#REF!".to_string());
                    };
                    let mapped = [a, b];
                    let rendered = axes
                        .iter()
                        .zip(mapped)
                        .map(|(axis, value)| render_axis(axis, value))
                        .collect::<Vec<_>>()
                        .join(":");
                    return Ok(format!("{prefix}{rendered}"));
                }
            }
        }
        if text.contains('[') || text.contains(']') || !prefix.is_empty() {
            return Err(Error::msg(format!(
                "暂不支持此公式引用：{prefix}{text}。请先转换为值。"
            )));
        }
        self.names.insert(text.clone());
        Ok(text)
    }

    fn map_cells(&self, prefix: &str, cells: &[CellRef]) -> String {
        let values: Vec<u32> = cells
            .iter()
            .map(|cell| {
                if self.by_columns {
                    column_index(&cell.col).unwrap_or(0)
                } else {
                    cell.row
                }
            })
            .collect();
        let mapped = if values.len() == 2 {
            self.interval(values[0], values[1]).map(|(a, b)| vec![a, b])
        } else if self.mapping.contains_key(&values[0]) {
            Some(vec![self.mapping[&values[0]]])
        } else {
            None
        };
        let Some(mapped) = mapped else {
            return "#REF!".to_string();
        };
        let rendered = cells
            .iter()
            .zip(mapped)
            .map(|(cell, value)| {
                let col = if self.by_columns {
                    column_letter(value)
                } else {
                    cell.col.clone()
                };
                let row = if self.by_columns { cell.row } else { value };
                let mut out = String::new();
                if cell.col_abs {
                    out.push('$');
                }
                out.push_str(&col);
                if cell.row_abs {
                    out.push('$');
                }
                out.push_str(&row.to_string());
                out
            })
            .collect::<Vec<_>>()
            .join(":");
        format!("{prefix}{rendered}")
    }

    pub fn formula(&mut self, formula: &str) -> Result<String> {
        let had_equals = formula.starts_with('=');
        let source = if had_equals {
            formula.to_string()
        } else {
            format!("={formula}")
        };
        let mut tokens =
            tokenize(&source).map_err(|_| Error::msg(format!("无法安全解析公式：{formula}")))?;
        for token in &mut tokens {
            if token.kind == Kind::Operand && token.subtype == Sub::Range {
                token.value = self.reference(&token.value)?;
            }
            if token.kind == Kind::Func && token.subtype == Sub::Open {
                let upper = token.value.to_ascii_uppercase();
                let name = upper.trim_start_matches('@');
                if matches!(
                    name.strip_prefix("_XLFN.").unwrap_or(name),
                    "INDIRECT(" | "OFFSET("
                ) {
                    return Err(Error::msg(
                        "INDIRECT/OFFSET 动态引用无法可靠地随拆分调整，请先将公式转换为值。",
                    ));
                }
            }
        }
        let body: String = tokens.iter().map(|token| token.value.as_str()).collect();
        Ok(if had_equals { format!("={body}") } else { body })
    }

    /// Shift a conditional-format or validation formula from the original anchor to the
    /// first kept cell, then remap that formula onto the output grid.
    pub fn map_rule_formula(&mut self, formula: &str, origin: &str, dest: &str) -> Result<String> {
        if formula.is_empty() {
            return Ok(String::new());
        }
        let had_equals = formula.starts_with('=');
        let shifted = translate_formula(
            &format!("={}", formula.trim_start_matches('=')),
            origin,
            dest,
        )
        .map_err(|_| Error::msg(format!("无法调整条件格式或数据验证公式：{formula}")))?;
        let mapped = self.formula(&shifted)?;
        Ok(if had_equals {
            mapped
        } else {
            mapped.trim_start_matches('=').to_string()
        })
    }
}

fn render_axis(axis: &AxisRef, value: u32) -> String {
    let body = if axis.is_col {
        column_letter(value)
    } else {
        value.to_string()
    };
    if axis.abs {
        format!("${body}")
    } else {
        body
    }
}

fn split_bang(text: &str) -> Option<(&str, &str)> {
    if text.starts_with('#') {
        return None;
    }
    if text.starts_with('\'') {
        let bytes = text.as_bytes();
        let mut i = 1;
        while i < bytes.len() {
            if bytes[i] == b'\'' {
                if bytes.get(i + 1) == Some(&b'\'') {
                    i += 2;
                    continue;
                }
                if bytes.get(i + 1) == Some(&b'!') {
                    let sheet = &text[..=i];
                    let rest = &text[i + 2..];
                    return (!rest.is_empty()).then_some((sheet, rest));
                }
                return None;
            }
            i += 1;
        }
        return None;
    }
    let (sheet, rest) = text.split_once('!')?;
    (!sheet.is_empty() && !rest.is_empty()).then_some((sheet, rest))
}

pub fn bisect_left(values: &[u32], target: u32) -> usize {
    values.partition_point(|value| *value < target)
}

pub fn bisect_right(values: &[u32], target: u32) -> usize {
    values.partition_point(|value| *value <= target)
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Kind {
    Literal,
    Operand,
    Func,
    Array,
    Paren,
    Sep,
    OpPre,
    OpIn,
    OpPost,
    Wspace,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Sub {
    None,
    Text,
    Number,
    Logical,
    Error,
    Range,
    Open,
    Close,
    Arg,
    Row,
}

#[derive(Clone, Debug)]
struct Token {
    value: String,
    kind: Kind,
    subtype: Sub,
}

impl Token {
    fn new(value: impl Into<String>, kind: Kind, subtype: Sub) -> Self {
        Self {
            value: value.into(),
            kind,
            subtype,
        }
    }

    fn operand(value: &str) -> Self {
        let subtype = if value.starts_with('"') {
            Sub::Text
        } else if value.starts_with('#') {
            Sub::Error
        } else if value.eq_ignore_ascii_case("TRUE") || value.eq_ignore_ascii_case("FALSE") {
            Sub::Logical
        } else if value.parse::<f64>().is_ok() {
            Sub::Number
        } else {
            Sub::Range
        };
        Self::new(value, Kind::Operand, subtype)
    }
}

fn tokenize(formula: &str) -> std::result::Result<Vec<Token>, ()> {
    if formula.is_empty() {
        return Ok(Vec::new());
    }
    if !formula.starts_with('=') {
        return Ok(vec![Token::new(formula, Kind::Literal, Sub::None)]);
    }
    let chars: Vec<char> = formula.chars().collect();
    let mut offset = 1;
    let mut items: Vec<Token> = Vec::new();
    let mut token: Vec<char> = Vec::new();
    let mut stack: Vec<Kind> = Vec::new();
    while offset < chars.len() {
        if consume_scientific(&chars, &mut offset, &mut token) {
            continue;
        }
        let ch = chars[offset];
        if is_token_ender(ch) {
            save_token(&mut items, &mut token);
        }
        match ch {
            '"' | '\'' => {
                let n = parse_string(&chars, offset, &mut items, &mut token)?;
                offset += n;
            }
            '[' => {
                let n = parse_brackets(&chars, offset, &mut token)?;
                offset += n;
            }
            '#' => {
                let n = parse_error(&chars, offset, &mut items, &mut token)?;
                offset += n;
            }
            // Keep static ranges such as B2:B5 and $B:$D together for interval mapping.
            // A function at either end needs a separate range operator, so B3:INDEX(
            // exposes both the cell reference and the function to every token consumer.
            ':' if token.is_empty() || starts_function(&chars[offset + 1..]) => {
                save_token(&mut items, &mut token);
                items.push(Token::new(":", Kind::OpIn, Sub::None));
                offset += 1;
            }
            ' ' | '\n' | '\r' | '\t' => {
                let n = parse_whitespace(&chars, offset, &mut items);
                offset += n;
            }
            '+' | '-' | '*' | '/' | '^' | '&' | '=' | '>' | '<' | '%' => {
                let n = parse_operator(&chars, offset, &mut items);
                offset += n;
            }
            '{' | '(' => {
                parse_opener(&chars, offset, &mut items, &mut token, &mut stack)?;
                offset += 1;
            }
            ')' | '}' => {
                parse_closer(ch, &mut items, &mut stack)?;
                offset += 1;
            }
            ';' | ',' => {
                parse_separator(ch, &mut items, &stack);
                offset += 1;
            }
            _ => {
                token.push(ch);
                offset += 1;
            }
        }
    }
    save_token(&mut items, &mut token);
    Ok(items)
}

fn starts_function(chars: &[char]) -> bool {
    chars
        .iter()
        .copied()
        .skip_while(char::is_ascii_whitespace)
        .find(|&ch| !ch.is_alphanumeric() && !matches!(ch, '_' | '.' | '@' | '\\'))
        == Some('(')
}

fn is_token_ender(ch: char) -> bool {
    matches!(
        ch,
        ',' | ';'
            | '}'
            | ')'
            | ' '
            | '+'
            | '-'
            | '*'
            | '/'
            | '^'
            | '&'
            | '='
            | '>'
            | '<'
            | '%'
            | '\n'
            | '\r'
            | '\t'
    )
}

fn save_token(items: &mut Vec<Token>, token: &mut Vec<char>) {
    if !token.is_empty() {
        let value: String = token.drain(..).collect();
        items.push(Token::operand(&value));
    }
}

fn parse_string(
    chars: &[char],
    offset: usize,
    items: &mut Vec<Token>,
    token: &mut Vec<char>,
) -> std::result::Result<usize, ()> {
    // A quoted string may follow a range operator, as in `'Sheet'!A1`.
    assert_empty(token, &[':'])?;
    let delim = chars[offset];
    let mut i = offset + 1;
    loop {
        if i >= chars.len() {
            return Err(());
        }
        if chars[i] == delim {
            if i + 1 < chars.len() && chars[i + 1] == delim {
                i += 2;
                continue;
            }
            i += 1;
            break;
        }
        i += 1;
    }
    let text: String = chars[offset..i].iter().collect();
    if delim == '"' {
        items.push(Token::operand(&text));
    } else {
        token.extend(text.chars());
    }
    Ok(i - offset)
}

fn assert_empty(token: &[char], can_follow: &[char]) -> std::result::Result<(), ()> {
    if let Some(last) = token.last() {
        if !can_follow.contains(last) {
            return Err(());
        }
    }
    Ok(())
}

fn parse_brackets(
    chars: &[char],
    offset: usize,
    token: &mut Vec<char>,
) -> std::result::Result<usize, ()> {
    let mut depth = 0i32;
    for (idx, ch) in chars[offset..].iter().enumerate() {
        if *ch == '[' {
            depth += 1;
        } else if *ch == ']' {
            depth -= 1;
            if depth == 0 {
                token.extend(chars[offset..offset + idx + 1].iter().copied());
                return Ok(idx + 1);
            }
        }
    }
    Err(())
}

fn parse_error(
    chars: &[char],
    offset: usize,
    items: &mut Vec<Token>,
    token: &mut Vec<char>,
) -> std::result::Result<usize, ()> {
    assert_empty(token, &['!'])?;
    const ERRORS: [&str; 14] = [
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
        "#CONNECT!",
        "#BLOCKED!",
        "#UNKNOWN!",
        "#FIELD!",
    ];
    let rest: String = chars[offset..].iter().collect();
    for err in ERRORS {
        if rest.starts_with(err) {
            let mut value: String = token.drain(..).collect();
            value.push_str(err);
            items.push(Token::operand(&value));
            return Ok(err.chars().count());
        }
    }
    Err(())
}

fn parse_whitespace(chars: &[char], offset: usize, items: &mut Vec<Token>) -> usize {
    let mut i = offset;
    while i < chars.len() && matches!(chars[i], ' ' | '\n' | '\r' | '\t') {
        i += 1;
    }
    let text: String = chars[offset..i].iter().collect();
    items.push(Token::new(text, Kind::Wspace, Sub::None));
    i - offset
}

fn parse_operator(chars: &[char], offset: usize, items: &mut Vec<Token>) -> usize {
    if offset + 1 < chars.len() {
        let pair: String = chars[offset..offset + 2].iter().collect();
        if matches!(pair.as_str(), ">=" | "<=" | "<>") {
            items.push(Token::new(pair, Kind::OpIn, Sub::None));
            return 2;
        }
    }
    let ch = chars[offset];
    let kind = if ch == '%' {
        Kind::OpPost
    } else if matches!(ch, '*' | '/' | '^' | '&' | '=' | '>' | '<') {
        Kind::OpIn
    } else {
        let prev = items.iter().rev().find(|token| token.kind != Kind::Wspace);
        let infix = prev.is_some_and(|token| {
            token.subtype == Sub::Close || token.kind == Kind::OpPost || token.kind == Kind::Operand
        });
        if infix {
            Kind::OpIn
        } else {
            Kind::OpPre
        }
    };
    items.push(Token::new(ch.to_string(), kind, Sub::None));
    1
}

fn parse_opener(
    chars: &[char],
    offset: usize,
    items: &mut Vec<Token>,
    token: &mut Vec<char>,
    stack: &mut Vec<Kind>,
) -> std::result::Result<(), ()> {
    let ch = chars[offset];
    let (value, kind) = if ch == '{' {
        if !token.is_empty() {
            return Err(());
        }
        ("{".to_string(), Kind::Array)
    } else if !token.is_empty() {
        let mut name: String = token.drain(..).collect();
        name.push('(');
        (name, Kind::Func)
    } else {
        ("(".to_string(), Kind::Paren)
    };
    items.push(Token::new(value, kind, Sub::Open));
    stack.push(kind);
    Ok(())
}

fn parse_closer(
    ch: char,
    items: &mut Vec<Token>,
    stack: &mut Vec<Kind>,
) -> std::result::Result<(), ()> {
    let kind = stack.pop().ok_or(())?;
    let expected = if kind == Kind::Array { '}' } else { ')' };
    if ch != expected {
        return Err(());
    }
    let value = if kind == Kind::Array { "}" } else { ")" };
    items.push(Token::new(value, kind, Sub::Close));
    Ok(())
}

fn parse_separator(ch: char, items: &mut Vec<Token>, stack: &[Kind]) {
    if ch == ';' {
        items.push(Token::new(";", Kind::Sep, Sub::Row));
        return;
    }
    let arg = matches!(stack.last(), Some(Kind::Func) | Some(Kind::Array));
    if arg {
        items.push(Token::new(",", Kind::Sep, Sub::Arg));
    } else {
        items.push(Token::new(",", Kind::OpIn, Sub::None));
    }
}

fn consume_scientific(chars: &[char], offset: &mut usize, token: &mut Vec<char>) -> bool {
    let ch = chars[*offset];
    if (ch != '+' && ch != '-') || token.is_empty() {
        return false;
    }
    // openpyxl: ^[1-9](\.[0-9]+)?[Ee]$
    let current: String = token.iter().collect();
    if !SN_RE.is_match(&current) {
        return false;
    }
    token.push(ch);
    *offset += 1;
    true
}

/// Move relative references from `origin` to `dest`. Absolute references stay put.
/// The formula must start with `=`. Returns a formula that still starts with `=`.
pub fn translate_formula(
    formula: &str,
    origin: &str,
    dest: &str,
) -> std::result::Result<String, String> {
    let (origin_row, origin_col) = anchor_parts(origin).map_err(|e| e.to_string())?;
    let (dest_row, dest_col) = anchor_parts(dest).map_err(|e| e.to_string())?;
    let row_delta = dest_row as i64 - origin_row as i64;
    let col_delta = dest_col as i64 - origin_col as i64;
    let tokens = tokenize(formula).map_err(|()| "无法解析".to_string())?;
    if tokens.is_empty() {
        return Ok(String::new());
    }
    if tokens[0].kind == Kind::Literal {
        return Ok(tokens[0].value.clone());
    }
    let mut out = String::from("=");
    for token in tokens {
        if token.kind == Kind::Operand && token.subtype == Sub::Range {
            out.push_str(&translate_range(&token.value, row_delta, col_delta)?);
        } else {
            out.push_str(&token.value);
        }
    }
    Ok(out)
}

fn anchor_parts(cell: &str) -> Result<(u32, u32)> {
    let parsed = parse_cell(cell).ok_or_else(|| Error::msg(format!("无效的锚点单元格：{cell}")))?;
    let col =
        column_index(&parsed.col).ok_or_else(|| Error::msg(format!("无效的锚点单元格：{cell}")))?;
    Ok((parsed.row, col))
}

fn translate_range(
    range: &str,
    row_delta: i64,
    col_delta: i64,
) -> std::result::Result<String, String> {
    let (ws, body) = if let Some((sheet, rest)) = split_bang(range) {
        (format!("{sheet}!"), rest)
    } else {
        (String::new(), range)
    };
    if let Some((a, b)) = body.split_once(':') {
        if parse_axis(a).is_some_and(|axis| !axis.is_col)
            && parse_axis(b).is_some_and(|axis| !axis.is_col)
        {
            return Ok(format!(
                "{ws}{}:{}",
                translate_row_token(a, row_delta)?,
                translate_row_token(b, row_delta)?
            ));
        }
        if parse_axis(a).is_some_and(|axis| axis.is_col)
            && parse_axis(b).is_some_and(|axis| axis.is_col)
        {
            return Ok(format!(
                "{ws}{}:{}",
                translate_col_token(a, col_delta)?,
                translate_col_token(b, col_delta)?
            ));
        }
        let parts = body
            .split(':')
            .map(|piece| translate_range(piece, row_delta, col_delta))
            .collect::<std::result::Result<Vec<_>, _>>()?;
        return Ok(format!("{ws}{}", parts.join(":")));
    }
    if let Some(cell) = parse_cell(body) {
        let col = translate_col_token(
            &format!("{}{}", if cell.col_abs { "$" } else { "" }, cell.col),
            col_delta,
        )?;
        let row = translate_row_token(
            &format!("{}{}", if cell.row_abs { "$" } else { "" }, cell.row),
            row_delta,
        )?;
        return Ok(format!("{ws}{col}{row}"));
    }
    Ok(range.to_string())
}

fn translate_row_token(token: &str, delta: i64) -> std::result::Result<String, String> {
    if let Some(rest) = token.strip_prefix('$') {
        return Ok(format!("${rest}"));
    }
    let row: i64 = token.parse().map_err(|_| "行号无效".to_string())?;
    let new_row = row + delta;
    if new_row <= 0 || new_row > 1_048_576 {
        return Err("Formula out of range".into());
    }
    Ok(new_row.to_string())
}

fn translate_col_token(token: &str, delta: i64) -> std::result::Result<String, String> {
    if let Some(rest) = token.strip_prefix('$') {
        return Ok(format!("${rest}"));
    }
    let index = column_index(token).ok_or_else(|| "列号无效".to_string())? as i64;
    let new_index = index + delta;
    if new_index <= 0 || new_index > 16384 {
        return Err("Formula out of range".into());
    }
    Ok(column_letter(new_index as u32))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn map_rows(formula: &str, pairs: &[(u32, u32)]) -> String {
        let included: Vec<u32> = pairs.iter().map(|(old, _)| *old).collect();
        let mut mapper = Mapper::new(&included, false, "Sheet", "Sheet");
        // Rebuild mapping in case the helper assumed enumerate order equals the pairs.
        mapper.mapping = pairs.iter().copied().collect();
        mapper.indices = {
            let mut keys: Vec<u32> = mapper.mapping.keys().copied().collect();
            keys.sort_unstable();
            keys
        };
        mapper.formula(formula).unwrap()
    }

    #[test]
    fn formula_tokens_and_absolute_references() {
        let result = map_rows(
            "=IF(A4=\"A4\",LOG10($B$4),SUM(B1:B6))",
            &[(1, 1), (4, 2), (6, 3)],
        );
        assert_eq!(result, "=IF(A2=\"A4\",LOG10($B$2),SUM(B1:B3))");
    }

    #[test]
    fn deleted_refs_are_errors_not_other_groups() {
        assert_eq!(
            map_rows("=B3+SUM(B2:B3)", &[(1, 1), (4, 2)]),
            "=#REF!+SUM(#REF!)"
        );
    }

    #[test]
    fn whole_axis_ranges() {
        assert_eq!(
            map_rows("=SUM($2:$6)+SUM(B:B)", &[(1, 1), (3, 2), (6, 3)]),
            "=SUM($2:$3)+SUM(B:B)"
        );
        let included = vec![1, 3, 6];
        let mut mapper = Mapper::new(&included, true, "Sheet", "Sheet");
        mapper.mapping = [(1, 1), (3, 2), (6, 3)].into_iter().collect();
        mapper.indices = vec![1, 3, 6];
        assert_eq!(
            mapper.formula("=SUM($B:$F)+SUM(2:6)").unwrap(),
            "=SUM($B:$C)+SUM(2:6)"
        );
    }

    #[test]
    fn escaped_unicode_sheet_and_other_sheet() {
        let mut mapper = Mapper::new(&[4], false, "财务'部", "财务'部");
        mapper.mapping = [(4, 1)].into_iter().collect();
        mapper.indices = vec![4];
        assert_eq!(mapper.formula("='财务''部'!B4").unwrap(), "='财务''部'!B1");
        let err = mapper.formula("=Other!B4").unwrap_err();
        assert!(err.to_string().contains("其他工作表"));
    }

    #[test]
    fn dynamic_reference_is_not_silently_corrupted() {
        let mut mapper = Mapper::new(&[4], false, "Sheet", "Sheet");
        let err = mapper.formula("=INDIRECT(\"B4\")").unwrap_err();
        assert!(err.to_string().contains("动态引用"));
    }

    #[test]
    fn function_range_endpoints_are_mapped_separately() {
        let mut mapper = Mapper::new(&[1, 3, 4], false, "Sheet", "乙");
        assert_eq!(
            mapper.formula("=SUM(B3:INDEX(B:B,ROW()))").unwrap(),
            "=SUM(B2:INDEX(B:B,ROW()))"
        );
        assert_eq!(
            mapper
                .formula("=SUM('Sheet'!$B$3: INDEX(B:B,ROW(B4)))")
                .unwrap(),
            "=SUM('乙'!$B$2: INDEX(B:B,ROW(B3)))"
        );
        assert_eq!(
            mapper
                .formula("=SUM(INDEX(B:B,ROW(B3)):B4)+SUM(B2:B4)")
                .unwrap(),
            "=SUM(INDEX(B:B,ROW(B2)):B3)+SUM(B2:B3)"
        );
        assert!(mapper.formula("=SUM(Other!B3:INDEX(B:B,ROW()))").is_err());
        assert!(mapper.names.is_empty());

        let mut columns = Mapper::new(&[1, 3, 4], true, "Sheet", "Sheet");
        assert_eq!(
            columns.formula("SUM(C2:INDEX(2:2,COLUMN(D2)))").unwrap(),
            "SUM(B2:INDEX(2:2,COLUMN(C2)))"
        );
    }

    #[test]
    fn function_ranges_shift_in_shared_formulas_and_rules() {
        let formula = "=SUM($B3:INDEX(B:B,ROW(B3)))";
        assert_eq!(
            translate_formula(formula, "C3", "D5").unwrap(),
            "=SUM($B5:INDEX(C:C,ROW(C5)))"
        );
        let mut mapper = Mapper::new(&[1, 5], false, "Sheet", "Sheet");
        assert_eq!(
            mapper.map_rule_formula(formula, "C3", "C5").unwrap(),
            "=SUM($B2:INDEX(B:B,ROW(B2)))"
        );
    }

    #[test]
    fn dynamic_functions_cannot_hide_in_range_endpoints() {
        let mut mapper = Mapper::new(&[1, 3], false, "Sheet", "Sheet");
        for formula in [
            "=SUM(B3:OFFSET(B3,0,0))",
            "=SUM(B3:indirect(\"B3\"))",
            "=SUM(B3: _xlfn.OFFSET(B3,0,0))",
            "=SUM(INDEX(B:B,1):INDIRECT(\"B3\"))",
        ] {
            let err = mapper.formula(formula).unwrap_err();
            assert!(err.to_string().contains("动态引用"), "{formula}: {err}");
        }
        let literal = r#"="B3:OFFSET(B3,0,0)""#;
        assert_eq!(mapper.formula(literal).unwrap(), literal);
    }

    #[test]
    fn renamed_sheet_is_quoted() {
        let mut mapper = Mapper::new(&[2, 3], false, "Sheet", "甲");
        mapper.mapping = [(2, 1), (3, 2)].into_iter().collect();
        mapper.indices = vec![2, 3];
        assert_eq!(mapper.formula("=Sheet!B3").unwrap(), "='甲'!B2");
    }

    #[test]
    fn cross_sheet_hyperlink_is_kept() {
        let mut mapper = Mapper::new(&[2], false, "Sheet", "Sheet");
        assert_eq!(mapper.hyperlink("说明!A1").unwrap(), "说明!A1");
        mapper.mapping = [(4, 3)].into_iter().collect();
        mapper.indices = vec![4];
        assert_eq!(mapper.hyperlink("Sheet!A4").unwrap(), "Sheet!A3");
        assert_eq!(mapper.hyperlink("Sheet!A3").unwrap(), "#REF!");
    }

    #[test]
    fn formula_edge_cases_whitespace_errors_booleans_sci_names_and_bounds() {
        let mut mapper = Mapper::new(&[1, 3], false, "Sheet1", "Sheet1");
        // Whitespace with \r and \t, lowercase booleans, modern errors, scientific notation
        assert_eq!(
            mapper
                .formula("=IF(true,\t0.5e-3+12e+5,\r\nfalse)")
                .unwrap(),
            "=IF(true,\t0.5e-3+12e+5,\r\nfalse)"
        );
        assert_eq!(
            mapper
                .formula("=IFERROR(A3,#SPILL!)+IFERROR(B1,#CALC!)")
                .unwrap(),
            "=IFERROR(A2,#SPILL!)+IFERROR(B1,#CALC!)"
        );
        assert_eq!(
            mapper.formula("=Sheet1!#REF!+A3").unwrap(),
            "=Sheet1!#REF!+A2"
        );
        // Out-of-grid names like XFE1 (> XFD) or A2000000 (> 1_048_576) must be recorded in mapper.names
        assert_eq!(
            mapper.formula("=SUM(XFE1,A2000000,A3)").unwrap(),
            "=SUM(XFE1,A2000000,A2)"
        );
        assert!(mapper.names.contains("XFE1"));
        assert!(mapper.names.contains("A2000000"));
        assert!(!mapper.names.contains("true"));
        assert!(!mapper.names.contains("false"));
        // Row translation must reject > 1_048_576
        assert!(translate_formula("=A1048576", "A1", "A2").is_err());
        assert_eq!(
            translate_formula("=A1048575", "A1", "A2").unwrap(),
            "=A1048576"
        );
    }
}
