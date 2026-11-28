/// Column and cell-reference helpers matching Excel's A1 notation.
pub fn column_index(letters: &str) -> Option<u32> {
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    let mut n: u32 = 0;
    for ch in letters.chars() {
        if !ch.is_ascii_alphabetic() {
            return None;
        }
        n = n
            .checked_mul(26)?
            .checked_add(u32::from(ch.to_ascii_uppercase()) - u32::from(b'A') + 1)?;
    }
    if (1..=16384).contains(&n) {
        Some(n)
    } else {
        None
    }
}

pub fn column_letter(mut n: u32) -> String {
    let mut out = Vec::new();
    while n > 0 {
        n -= 1;
        out.push(b'A' + (n % 26) as u8);
        n /= 26;
    }
    out.reverse();
    String::from_utf8(out).unwrap_or_default()
}

/// Excel's `quote_sheetname`: always wrap, and double embedded quotes.
pub fn quote_sheetname(name: &str) -> String {
    format!("'{}'", name.replace('\'', "''"))
}

pub fn decode_sheet_token(sheet: &str) -> String {
    if sheet.starts_with('\'') && sheet.ends_with('\'') && sheet.len() >= 2 {
        sheet[1..sheet.len() - 1].replace("''", "'")
    } else {
        sheet.to_string()
    }
}

pub fn same_sheet(a: &str, b: &str) -> bool {
    a.to_lowercase() == b.to_lowercase()
}

#[derive(Clone, Debug)]
pub struct CellRef {
    pub col_abs: bool,
    pub col: String,
    pub row_abs: bool,
    pub row: u32,
}

pub fn parse_cell(text: &str) -> Option<CellRef> {
    let bytes = text.as_bytes();
    let mut i = 0;
    let col_abs = if bytes.first() == Some(&b'$') {
        i = 1;
        true
    } else {
        false
    };
    let col_start = i;
    while i < bytes.len() && bytes[i].is_ascii_alphabetic() {
        i += 1;
    }
    if i == col_start || i - col_start > 3 {
        return None;
    }
    let col = text[col_start..i].to_string();
    let row_abs = if i < bytes.len() && bytes[i] == b'$' {
        i += 1;
        true
    } else {
        false
    };
    if i >= bytes.len() || !bytes[i].is_ascii_digit() || bytes[i] == b'0' {
        return None;
    }
    let row: u32 = text[i..].parse().ok()?;
    if row == 0 {
        return None;
    }
    // Reject leftover characters. `parse` above already requires the tail to be the row,
    // but a trailing letter would have failed the digit check only if we sliced wrong.
    if text[i..].bytes().any(|b| !b.is_ascii_digit()) {
        return None;
    }
    Some(CellRef {
        col_abs,
        col,
        row_abs,
        row,
    })
}

#[derive(Clone, Debug)]
pub struct AxisRef {
    pub abs: bool,
    pub is_col: bool,
    pub text: String,
}

pub fn parse_axis(text: &str) -> Option<AxisRef> {
    let bytes = text.as_bytes();
    let mut i = 0;
    let abs = if bytes.first() == Some(&b'$') {
        i = 1;
        true
    } else {
        false
    };
    let body = &text[i..];
    if body.is_empty() {
        return None;
    }
    if body.bytes().all(|b| b.is_ascii_alphabetic()) && body.len() <= 3 {
        return Some(AxisRef {
            abs,
            is_col: true,
            text: body.to_string(),
        });
    }
    if body.bytes().all(|b| b.is_ascii_digit()) && !body.starts_with('0') {
        return Some(AxisRef {
            abs,
            is_col: false,
            text: body.to_string(),
        });
    }
    None
}

pub fn cell_string(col_abs: bool, col: &str, row_abs: bool, row: u32) -> String {
    let mut out = String::new();
    if col_abs {
        out.push('$');
    }
    out.push_str(col);
    if row_abs {
        out.push('$');
    }
    out.push_str(&row.to_string());
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn columns_roundtrip() {
        assert_eq!(column_index("A"), Some(1));
        assert_eq!(column_index("Z"), Some(26));
        assert_eq!(column_index("AA"), Some(27));
        assert_eq!(column_index("XFD"), Some(16384));
        assert_eq!(column_index("XFE"), None);
        assert_eq!(column_letter(1), "A");
        assert_eq!(column_letter(27), "AA");
        assert_eq!(column_letter(16384), "XFD");
    }
}
