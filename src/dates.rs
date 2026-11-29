//! Excel date serials and the general-format number text used for grouping.
//!
//! Grouping follows the Python tool: integers render as integers, other numbers use
//! 15 significant digits (Python `format(n, ".15g")`), and date-formatted cells use
//! `2026-09-25` or `2026-09-25 08:30:00`.

#[derive(Clone, Debug, PartialEq)]
pub struct Ymd {
    pub year: i32,
    pub month: u32,
    pub day: u32,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Hms {
    pub hour: u32,
    pub minute: u32,
    pub second: u32,
    pub millisecond: u32,
}

#[derive(Clone, Debug, PartialEq)]
pub enum ExcelValue {
    Empty,
    Bool(bool),
    Number(f64),
    Text(String),
    Date(Ymd),
    DateTime(Ymd, Hms),
    Time(Hms),
    Error(String),
    Formula(String),
}

impl ExcelValue {
    /// Text used to group and name a key cell. Formula and error cells are rejected by the caller.
    pub fn group_text(&self) -> Option<String> {
        let text = match self {
            ExcelValue::Empty => return None,
            ExcelValue::Bool(true) => "TRUE".to_string(),
            ExcelValue::Bool(false) => "FALSE".to_string(),
            ExcelValue::Number(n) => format_number(*n),
            ExcelValue::Text(text) => text.clone(),
            ExcelValue::Date(d) => format!("{:04}-{:02}-{:02}", d.year, d.month, d.day),
            ExcelValue::DateTime(d, t) => format!(
                "{:04}-{:02}-{:02} {}",
                d.year,
                d.month,
                d.day,
                format_hms(t)
            ),
            ExcelValue::Time(t) => format_hms(t),
            ExcelValue::Error(text) => text.clone(),
            ExcelValue::Formula(text) => text.clone(),
        };
        let trimmed = text.trim();
        if trimmed.is_empty() {
            None
        } else {
            Some(trimmed.to_string())
        }
    }
}

fn format_hms(t: &Hms) -> String {
    if t.millisecond == 0 {
        format!("{:02}:{:02}:{:02}", t.hour, t.minute, t.second)
    } else {
        format!(
            "{:02}:{:02}:{:02}.{:06}",
            t.hour,
            t.minute,
            t.second,
            t.millisecond * 1000
        )
    }
}

pub fn format_number(value: f64) -> String {
    if value.is_nan() {
        return "nan".to_string();
    }
    if value.is_infinite() {
        return if value.is_sign_negative() {
            "-inf".to_string()
        } else {
            "inf".to_string()
        };
    }
    if value == 0.0 {
        return "0".to_string();
    }
    // Excel / the Python tool treat an exact integer inside this range as its decimal text,
    // so 3.0 groups with 3 and with the text "3".
    if value.fract() == 0.0 && value.abs() < 1e15 && value.abs() < (i64::MAX as f64) {
        return format!("{}", value as i64);
    }
    format_g15(value)
}

/// Python `format(value, ".15g")` for the non-integer path.
pub fn format_g15(value: f64) -> String {
    if value.is_nan() {
        return "nan".to_string();
    }
    if value.is_infinite() {
        return if value.is_sign_negative() {
            "-inf".into()
        } else {
            "inf".into()
        };
    }
    let negative = value.is_sign_negative();
    let abs = value.abs();
    if abs == 0.0 {
        return if negative { "-0".into() } else { "0".into() };
    }
    // Use Rust's exact decimal scientific formatter to get 15 rounded significant digits
    // without risking `10f64.powi(...)` overflow/underflow on extreme magnitudes.
    let sci = format!("{abs:.14e}");
    let (mantissa, exp_str) = sci.split_once('e').expect("scientific format");
    let exp: i32 = exp_str.parse().expect("exponent");
    let digits: String = mantissa.chars().filter(|ch| *ch != '.').collect();
    let trimmed = digits.trim_end_matches('0');
    let trimmed = if trimmed.is_empty() { "0" } else { trimmed };
    let body = if (-4..15).contains(&exp) {
        if exp >= 0 {
            let int_len = (exp + 1) as usize;
            if trimmed.len() <= int_len {
                format!("{trimmed}{}", "0".repeat(int_len - trimmed.len()))
            } else {
                format!("{}.{}", &trimmed[..int_len], &trimmed[int_len..])
            }
        } else {
            format!("0.{}{trimmed}", "0".repeat((-exp - 1) as usize))
        }
    } else {
        let rendered_mantissa = if trimmed.len() == 1 {
            trimmed.to_string()
        } else {
            format!("{}.{}", &trimmed[..1], &trimmed[1..])
        };
        let sign = if exp >= 0 { '+' } else { '-' };
        format!("{rendered_mantissa}e{sign}{:02}", exp.abs())
    };
    if negative {
        format!("-{body}")
    } else {
        body
    }
}

/// Parse an ISO-8601 date, datetime, or time value from an OOXML `t="d"` cell.
pub fn parse_iso_date(raw: &str) -> Option<ExcelValue> {
    let text = raw.trim();
    if text.is_empty() {
        return None;
    }
    // Strip optional trailing timezone (`Z`, `+HH:MM`, `-HH:MM`) for datetime strings.
    if let Some((date_part, time_part)) = text.split_once('T').or_else(|| text.split_once(' ')) {
        let ymd = parse_ymd(date_part)?;
        let time_clean = strip_tz(time_part);
        let hms = parse_hms(time_clean)?;
        if hms.hour == 0 && hms.minute == 0 && hms.second == 0 && hms.millisecond == 0 {
            return Some(ExcelValue::Date(ymd));
        }
        return Some(ExcelValue::DateTime(ymd, hms));
    }
    if let Some(ymd) = parse_ymd(text) {
        return Some(ExcelValue::Date(ymd));
    }
    if let Some(hms) = parse_hms(strip_tz(text)) {
        return Some(ExcelValue::Time(hms));
    }
    None
}

fn strip_tz(time_part: &str) -> &str {
    let s = time_part.trim_end_matches(['Z', 'z']);
    if let Some(pos) = s.rfind(['+', '-']) {
        if pos >= 5 {
            return &s[..pos];
        }
    }
    s
}

fn parse_ymd(text: &str) -> Option<Ymd> {
    let mut parts = text.split('-');
    let year: i32 = parts.next()?.parse().ok()?;
    let month: u32 = parts.next()?.parse().ok()?;
    let day: u32 = parts.next()?.parse().ok()?;
    if parts.next().is_some() || !(1..=12).contains(&month) || !(1..=31).contains(&day) {
        return None;
    }
    Some(Ymd { year, month, day })
}

fn parse_hms(text: &str) -> Option<Hms> {
    let mut parts = text.split(':');
    let hour: u32 = parts.next()?.parse().ok()?;
    let minute: u32 = parts.next()?.parse().ok()?;
    let sec_raw = parts.next().unwrap_or("0");
    if parts.next().is_some() {
        return None;
    }
    let (sec_str, frac_str) = sec_raw.split_once('.').unwrap_or((sec_raw, ""));
    let second: u32 = sec_str.parse().ok()?;
    if hour > 23 || minute > 59 || second > 59 {
        return None;
    }
    let millisecond = if frac_str.is_empty() {
        0
    } else {
        let digits: String = frac_str.chars().take(3).collect();
        let padded = format!("{digits:0<3}");
        padded.parse::<u32>().ok()?
    };
    Some(Hms {
        hour,
        minute,
        second,
        millisecond,
    })
}

pub fn is_date_format(fmt: &str) -> bool {
    let fmt = fmt.split(';').next().unwrap_or(fmt);
    let stripped = strip_format_noise(fmt);
    let chars: Vec<char> = stripped.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        let ch = chars[i];
        if ch == '\\' {
            i += 2;
            continue;
        }
        if matches!(
            ch,
            'd' | 'm' | 'h' | 'y' | 's' | 'D' | 'M' | 'H' | 'Y' | 'S'
        ) {
            let preceded = i > 0 && (chars[i - 1] == '_' || chars[i - 1] == '\\');
            if !preceded {
                return true;
            }
        }
        i += 1;
    }
    false
}

fn strip_format_noise(fmt: &str) -> String {
    let mut out = String::new();
    let chars: Vec<char> = fmt.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '"' {
            i += 1;
            while i < chars.len() && chars[i] != '"' {
                i += 1;
            }
            if i < chars.len() {
                i += 1;
            }
            continue;
        }
        if chars[i] == '[' {
            let rest: String = chars[i + 1..].iter().collect();
            let keep = rest.starts_with("hh]")
                || rest.starts_with("h]")
                || rest.starts_with("mm]")
                || rest.starts_with("m]")
                || rest.starts_with("ss]")
                || rest.starts_with("s]");
            if !keep {
                i += 1;
                while i < chars.len() && chars[i] != ']' {
                    i += 1;
                }
                if i < chars.len() {
                    i += 1;
                }
                continue;
            }
        }
        out.push(chars[i]);
        i += 1;
    }
    out
}

/// Convert an Excel serial to a date or time, using the workbook epoch.
pub fn from_excel(value: f64, epoch_1904: bool) -> ExcelValue {
    if !value.is_finite() {
        return ExcelValue::Number(value);
    }
    let day_f = value.trunc();
    let fraction = value.fract();
    let ms_total = (fraction * 86_400_000.0).round() as i64;
    let diff_days = ms_total.div_euclid(86_400_000);
    let ms = ms_total.rem_euclid(86_400_000) as u32;
    if (0.0..1.0).contains(&value) && diff_days == 0 {
        return ExcelValue::Time(hms_from_ms(ms));
    }
    let mut day = day_f as i64 + diff_days;
    if !epoch_1904 && value > 0.0 && value < 60.0 {
        day += 1;
    }
    let epoch_unix = if epoch_1904 { -24107 } else { -25569 };
    let unix = epoch_unix + day;
    let ymd = civil_from_days(unix);
    let time = hms_from_ms(ms);
    if time.hour == 0 && time.minute == 0 && time.second == 0 && time.millisecond == 0 {
        ExcelValue::Date(ymd)
    } else {
        ExcelValue::DateTime(ymd, time)
    }
}

fn hms_from_ms(ms: u32) -> Hms {
    let hour = ms / 3_600_000;
    let ms = ms % 3_600_000;
    let minute = ms / 60_000;
    let ms = ms % 60_000;
    let second = ms / 1000;
    let millisecond = ms % 1000;
    Hms {
        hour,
        minute,
        second,
        millisecond,
    }
}

/// Howard Hinnant's `civil_from_days`. `z` is days since the Unix epoch.
pub fn civil_from_days(z: i64) -> Ymd {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let y = if m <= 2 { y + 1 } else { y };
    Ymd {
        year: y as i32,
        month: m as u32,
        day: d as u32,
    }
}

pub fn builtin_number_format(id: u32) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "\"$\"#,##0_);(\"$\"#,##0)",
        6 => "\"$\"#,##0_);[Red](\"$\"#,##0)",
        7 => "\"$\"#,##0.00_);(\"$\"#,##0.00)",
        8 => "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        27 => "yyyy\"年\"m\"月\"",
        28 => "m\"月\"d\"日\"",
        29 => "m\"月\"d\"日\"",
        30 => "m-d-yy",
        31 => "yyyy\"年\"m\"月\"d\"日\"",
        32 => "h\"时\"mm\"分\"",
        33 => "h\"时\"mm\"分\"ss\"秒\"",
        34 => "上午/下午h\"时\"mm\"分\"",
        35 => "上午/下午h\"时\"mm\"分\"ss\"秒\"",
        36 => "yyyy\"年\"m\"月\"",
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        50 => "yyyy\"年\"m\"月\"",
        51 => "m\"月\"d\"日\"",
        52 => "yyyy\"年\"m\"月\"",
        53 => "m\"月\"d\"日\"",
        54 => "m\"月\"d\"日\"",
        55 => "上午/下午h\"时\"mm\"分\"",
        56 => "上午/下午h\"时\"mm\"分\"ss\"秒\"",
        57 => "yyyy\"年\"m\"月\"",
        58 => "m\"月\"d\"日\"",
        _ => return None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn numbers_follow_excel_general_text() {
        assert_eq!(format_number(3.0), "3");
        assert_eq!(format_number(0.1 + 0.2), "0.3");
        assert_eq!(format_number(1.2300000000000002), "1.23");
        assert_eq!(format_number(1e15), "1e+15");
        assert_eq!(format_number(1e-5), "1e-05");
        assert_eq!(format_number(1e-4), "0.0001");
        assert_eq!(format_number(1.2345678901234567e20), "1.23456789012346e+20");
        // Tiny sub-1e-294 numbers must never overflow to NaN.
        assert_eq!(format_number(1e-300), "1e-300");
        assert_eq!(format_number(-2.5e-305), "-2.5e-305");
        assert!(!format_number(f64::from_bits(1)).contains("nan"));
        assert!(!format_number(f64::MAX).contains("nan"));
        assert_eq!(ExcelValue::Bool(true).group_text().as_deref(), Some("TRUE"));
        assert_eq!(
            ExcelValue::Text(" x ".into()).group_text().as_deref(),
            Some("x")
        );
        assert_eq!(ExcelValue::Text("  ".into()).group_text(), None);
    }

    #[test]
    fn dates_follow_openpyxl() {
        assert_eq!(
            from_excel(1.0, false).group_text().as_deref(),
            Some("1900-01-01")
        );
        assert_eq!(
            from_excel(61.0, false).group_text().as_deref(),
            Some("1900-03-01")
        );
        assert_eq!(
            from_excel(44828.0, true).group_text().as_deref(),
            Some("2026-09-25")
        );
        assert_eq!(
            from_excel(46290.354166666664, false)
                .group_text()
                .as_deref(),
            Some("2026-09-25 08:30:00")
        );
        assert!(is_date_format("yyyy-mm-dd"));
        assert!(is_date_format("h:mm:ss"));
        assert!(!is_date_format("0.00"));
        assert!(!is_date_format("General"));
        for id in (27..=36).chain(50..=58) {
            let fmt = builtin_number_format(id).expect("CJK builtin date format");
            assert!(
                is_date_format(fmt),
                "id {id} ({fmt}) should be a date format"
            );
        }
        assert_eq!(
            parse_iso_date("2026-09-25")
                .and_then(|v| v.group_text())
                .as_deref(),
            Some("2026-09-25")
        );
        assert_eq!(
            parse_iso_date("2026-09-25T00:00:00Z")
                .and_then(|v| v.group_text())
                .as_deref(),
            Some("2026-09-25")
        );
        assert_eq!(
            parse_iso_date("2026-09-25T08:30:00")
                .and_then(|v| v.group_text())
                .as_deref(),
            Some("2026-09-25 08:30:00")
        );
    }
}
