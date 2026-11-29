//! Remembers the same fields as the Python tool, in the same JSON file, so a person who
//! already used the old program keeps their last choices.

use serde_json::Value;
use std::fs;
use std::path::{Path, PathBuf};

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Settings {
    pub mode: String,
    pub header_rows: String,
    pub footer_rows: String,
    pub key_column: String,
    pub header_cols: String,
    pub footer_cols: String,
    pub key_row: String,
    pub output_mode: String,
    pub name_template: String,
    pub last_dir: String,
}

impl Default for Settings {
    fn default() -> Self {
        Self {
            mode: "column".into(),
            header_rows: "1".into(),
            footer_rows: "0".into(),
            key_column: "1".into(),
            header_cols: "1".into(),
            footer_cols: "0".into(),
            key_row: "1".into(),
            output_mode: "files".into(),
            name_template: crate::names::DEFAULT_NAME_TEMPLATE.into(),
            last_dir: String::new(),
        }
    }
}

pub fn settings_path() -> PathBuf {
    let base = if cfg!(windows) {
        std::env::var_os("APPDATA")
            .map(PathBuf::from)
            .unwrap_or_else(home_dir)
    } else if cfg!(target_os = "macos") {
        home_dir().join("Library").join("Application Support")
    } else {
        std::env::var_os("XDG_CONFIG_HOME")
            .map(PathBuf::from)
            .unwrap_or_else(|| home_dir().join(".config"))
    };
    base.join("ExcelSplitter").join("settings.json")
}

pub fn load_settings(path: &Path) -> Settings {
    let Ok(text) = fs::read_to_string(path) else {
        return Settings::default();
    };
    let Ok(value) = serde_json::from_str::<Value>(&text) else {
        return Settings::default();
    };
    let Some(object) = value.as_object() else {
        return Settings::default();
    };
    let mut settings = Settings::default();
    if let Some(mode) = text_field(object, "mode") {
        if mode == "column" || mode == "row" {
            settings.mode = mode;
        }
    }
    if let Some(mode) = text_field(object, "output_mode") {
        if mode == "files" || mode == "workbook" {
            settings.output_mode = mode;
        }
    }
    assign_digits(&mut settings.header_rows, object, "header_rows");
    assign_digits(&mut settings.footer_rows, object, "footer_rows");
    assign_digits(&mut settings.key_column, object, "key_column");
    assign_digits(&mut settings.header_cols, object, "header_cols");
    assign_digits(&mut settings.footer_cols, object, "footer_cols");
    assign_digits(&mut settings.key_row, object, "key_row");
    if let Some(template) = text_field(object, "name_template") {
        settings.name_template = template;
    }
    if let Some(dir) = text_field(object, "last_dir") {
        settings.last_dir = dir;
    }
    settings
}

pub fn save_settings(path: &Path, settings: &Settings) {
    let body = serde_json::json!({
        "mode": settings.mode,
        "header_rows": settings.header_rows,
        "footer_rows": settings.footer_rows,
        "key_column": settings.key_column,
        "header_cols": settings.header_cols,
        "footer_cols": settings.footer_cols,
        "key_row": settings.key_row,
        "output_mode": settings.output_mode,
        "name_template": settings.name_template,
        "last_dir": settings.last_dir,
    });
    if let Some(parent) = path.parent() {
        let _ = fs::create_dir_all(parent);
    }
    let temp = path.with_extension("tmp");
    if fs::write(
        &temp,
        serde_json::to_string_pretty(&body).unwrap_or_default(),
    )
    .is_ok()
    {
        let _ = fs::rename(&temp, path);
    }
}

fn text_field(object: &serde_json::Map<String, Value>, key: &str) -> Option<String> {
    object.get(key).and_then(Value::as_str).map(str::to_string)
}

fn assign_digits(slot: &mut String, object: &serde_json::Map<String, Value>, key: &str) {
    if let Some(value) = text_field(object, key) {
        if !value.is_empty() && value.bytes().all(|byte| byte.is_ascii_digit()) {
            *slot = value;
        }
    }
}

fn home_dir() -> PathBuf {
    std::env::var_os("HOME")
        .or_else(|| std::env::var_os("USERPROFILE"))
        .map(PathBuf::from)
        .unwrap_or_else(|| PathBuf::from("."))
}
