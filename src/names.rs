//! File names, worksheet titles and the `{文件名}_{关键字}` template.
//! Behaviour matches the Python tool, including Windows reserved device names.

use crate::error::{Error, Result};
use regex::Regex;
use std::collections::HashSet;
use std::sync::LazyLock;

pub const DEFAULT_NAME_TEMPLATE: &str = "{文件名}_{关键字}";
const NAME_FIELDS: [&str; 4] = ["文件名", "关键字", "序号", "工作表"];

static PLACEHOLDER: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"\{([^{}]*)\}").expect("placeholder"));
static ILLEGAL_FILE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r#"[\u0000-\u001f\\/:*?"<>|]+"#).expect("file"));
static DEVICE: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r"(?i)^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\..*)?$").expect("device")
});
static ILLEGAL_SHEET: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"[\u0000-\u001f\\/?*\[\]:]+").expect("sheet"));

pub fn safe_file_name(name: &str, limit: usize) -> String {
    let cleaned = ILLEGAL_FILE.replace_all(name.trim(), "_");
    let mut cleaned: String = cleaned.chars().take(limit).collect();
    let trimmed = cleaned.trim_end_matches([' ', '.']).to_string();
    cleaned = if trimmed.is_empty() {
        "未命名".to_string()
    } else {
        trimmed
    };
    if DEVICE.is_match(&cleaned) {
        cleaned.insert(0, '_');
    }
    cleaned
}

pub fn unique_name(stem: &str, used: &mut HashSet<String>, suffix: &str) -> String {
    let mut name = format!("{stem}{suffix}");
    let mut number = 2u32;
    while used.contains(&name.to_lowercase()) {
        name = format!("{stem}_{number}{suffix}");
        number += 1;
    }
    used.insert(name.to_lowercase());
    name
}

pub fn validate_name_template(template: &str) -> Result<()> {
    if template.trim().is_empty() {
        return Err(Error::msg("文件命名规则不能为空。"));
    }
    let fields: Vec<&str> = PLACEHOLDER
        .captures_iter(template)
        .map(|cap| cap.get(1).map(|m| m.as_str()).unwrap_or(""))
        .collect();
    if let Some(unknown) = fields
        .iter()
        .copied()
        .find(|field| !NAME_FIELDS.contains(field))
    {
        return Err(Error::msg(format!(
            "文件命名规则含未知占位符 {{{unknown}}}；可用 {{文件名}}、{{关键字}}、{{序号}}、{{工作表}}。"
        )));
    }
    let rest = PLACEHOLDER.replace_all(template, "");
    if rest.contains('{') || rest.contains('}') {
        return Err(Error::msg("文件命名规则中的花括号不成对。"));
    }
    if !fields.contains(&"关键字") && !fields.contains(&"序号") {
        return Err(Error::msg(
            "文件命名规则必须包含 {关键字} 或 {序号}，否则无法区分各个文件。",
        ));
    }
    Ok(())
}

pub fn plan_file_names(
    template: &str,
    source_stem: &str,
    sheet_title: &str,
    group_names: &[String],
    reserved: impl IntoIterator<Item = impl AsRef<str>>,
) -> Result<Vec<String>> {
    validate_name_template(template)?;
    let mut used: HashSet<String> = reserved
        .into_iter()
        .map(|name| name.as_ref().to_lowercase())
        .collect();
    let width = group_names.len().to_string().len().max(1);
    let mut names = Vec::with_capacity(group_names.len());
    for (index, group_name) in group_names.iter().enumerate() {
        let number = format!("{:0width$}", index + 1);
        let stem = PLACEHOLDER.replace_all(template, |caps: &regex::Captures| {
            let field = caps.get(1).map(|m| m.as_str()).unwrap_or("");
            let value = match field {
                "文件名" => source_stem,
                "关键字" => group_name.as_str(),
                "序号" => number.as_str(),
                "工作表" => sheet_title,
                _ => "",
            };
            safe_file_name(value, 80)
        });
        names.push(unique_name(&safe_file_name(&stem, 180), &mut used, ".xlsx"));
    }
    Ok(names)
}

pub fn safe_sheet_title(name: &str, used: &mut HashSet<String>) -> String {
    let cleaned = ILLEGAL_SHEET.replace_all(name, "_");
    let truncated: String = cleaned.trim().chars().take(31).collect();
    let mut title = truncated.trim().trim_matches('\'').to_string();
    if title.is_empty() {
        title = "未命名".to_string();
    }
    if title.to_lowercase() == "history" {
        let base: String = title.chars().take(30).collect();
        title = format!("{base}_");
    }
    let base = title.clone();
    let mut number = 2u32;
    while used.contains(&title.to_lowercase()) {
        let tail = format!("_{number}");
        let keep = 31usize.saturating_sub(tail.chars().count());
        let head: String = base.chars().take(keep).collect();
        title = format!("{head}{tail}");
        number += 1;
    }
    used.insert(title.to_lowercase());
    title
}

pub fn plan_sheet_titles(group_names: &[String]) -> Vec<String> {
    let mut used = HashSet::new();
    group_names
        .iter()
        .map(|name| safe_sheet_title(name, &mut used))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sheet_titles_are_valid_and_unique() {
        let mut used = HashSet::new();
        let long = "x".repeat(40);
        let names = [
            "a/b",
            "A_B",
            "'引号'",
            "History",
            long.as_str(),
            long.as_str(),
            " ",
        ];
        let titles: Vec<_> = names
            .into_iter()
            .map(|name| safe_sheet_title(name, &mut used))
            .collect();
        assert_eq!(titles[0], "a_b");
        assert_eq!(titles[1], "A_B_2");
        assert_eq!(titles[2], "引号");
        assert_eq!(titles[3], "History_");
        assert_eq!(titles[4].chars().count(), 31);
        assert_eq!(titles[5].chars().count(), 31);
        assert_ne!(titles[4], titles[5]);
        assert_eq!(titles[6], "未命名");
    }

    #[test]
    fn name_template_rules() {
        let names = plan_file_names(
            DEFAULT_NAME_TEMPLATE,
            "表",
            "S",
            &["甲".into(), "A/B".into()],
            ["表_甲.xlsx"],
        )
        .unwrap();
        assert_eq!(names, ["表_甲_2.xlsx", "表_A_B.xlsx"]);
        let many: Vec<String> = (0..10).map(|i| i.to_string()).collect();
        let none: [&str; 0] = [];
        let names =
            plan_file_names("{序号}-{关键字}（{工作表}）", "表", "分配", &many, none).unwrap();
        assert_eq!(names[0], "01-0（分配）.xlsx");
        assert_eq!(names[9], "10-9（分配）.xlsx");
        let names =
            plan_file_names("{关键字}", "表", "S", &["CON".into(), "con".into()], none).unwrap();
        assert_eq!(names, ["_CON.xlsx", "_con_2.xlsx"]);
        assert!(validate_name_template("")
            .unwrap_err()
            .to_string()
            .contains("不能为空"));
        assert!(validate_name_template("{文件名}")
            .unwrap_err()
            .to_string()
            .contains("必须包含"));
        assert!(validate_name_template("{关键词}")
            .unwrap_err()
            .to_string()
            .contains("未知占位符"));
        assert!(validate_name_template("{关键字")
            .unwrap_err()
            .to_string()
            .contains("花括号"));
    }

    #[test]
    fn windows_filename_rules() {
        for name in ["CON", "aux.txt", "LPT1", "com¹"] {
            assert!(safe_file_name(name, 80).starts_with('_'), "{name}");
        }
        assert_eq!(safe_file_name("x. ", 80), "x");
        assert_eq!(safe_file_name("a\u{0001}b", 80), "a_b");
    }
}
