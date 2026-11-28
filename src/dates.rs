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
    let (rounded, exp) = round_sig(abs, 15);
    let body = if !(-4..15).contains(&exp) {
        render_sci(rounded, exp, 15)
    } else {
        render_fixed(rounded, exp, 15)
    };
    if negative {
        format!("-{body}")
    } else {
        body
    }
}

fn round_sig(abs: f64, sig: i32) -> (f64, i32) {
    let mut exp = decimal_exp(abs);
    let mut scale = 10f64.powi(sig - 1 - exp);
    let mut rounded = (abs * scale).round() / scale;
    if rounded == 0.0 {
        return (0.0, exp);
    }
    let exp2 = decimal_exp(rounded);
    if exp2 != exp {
        exp = exp2;
        scale = 10f64.powi(sig - 1 - exp);
        rounded = (abs * scale).round() / scale;
        if rounded > 0.0 {
            exp = decimal_exp(rounded);
        }
    }
    (rounded, exp)
}

fn decimal_exp(abs: f64) -> i32 {
    let mut exp = abs.log10().floor() as i32;
    // log10 is not exact on powers of ten.
    for _ in 0..4 {
        let pow = 10f64.powi(exp);
        if abs < pow {
            exp -= 1;
        } else if abs >= pow * 10.0 {
            exp += 1;
        } else {
            break;
        }
    }
    exp
}

fn render_fixed(rounded: f64, exp: i32, sig: i32) -> String {
    let decimals = (sig - 1 - exp).max(0) as usize;
    let mut text = format!("{rounded:.decimals$}");
    strip_trailing_zeros(&mut text);
    if text.is_empty() || text == "-" {
        "0".into()
    } else {
        text
    }
}

fn render_sci(rounded: f64, exp: i32, sig: i32) -> String {
    let mantissa = if exp == 0 {
        rounded
    } else {
        rounded / 10f64.powi(exp)
    };
    let decimals = (sig - 1) as usize;
    let mut text = format!("{mantissa:.decimals$}");
    strip_trailing_zeros(&mut text);
    let sign = if exp >= 0 { '+' } else { '-' };
    format!("{text}e{sign}{:02}", exp.abs())
}

fn strip_trailing_zeros(text: &mut String) {
    if text.contains('.') {
        while text.ends_with('0') {
            text.pop();
        }
        if text.ends_with('.') {
            text.pop();
        }
    }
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
        if matches!(ch, 'd' | 'm' | 'h' | 'y' | 's' | 'D' | 'M' | 'H' | 'Y' | 'S') {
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
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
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
        assert_eq!(format_number(1.2345678901234567e20), "1.23456789012346e+20");
        assert_eq!(ExcelValue::Bool(true).group_text().as_deref(), Some("TRUE"));
        assert_eq!(ExcelValue::Text(" x ".into()).group_text().as_deref(), Some("x"));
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
            from_excel(46290.354166666664, false).group_text().as_deref(),
            Some("2026-09-25 08:30:00")
        );
        assert!(is_date_format("yyyy-mm-dd"));
        assert!(is_date_format("h:mm:ss"));
        assert!(!is_date_format("0.00"));
        assert!(!is_date_format("General"));
    }
}
