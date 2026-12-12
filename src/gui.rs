//! Chinese desktop interface. Reading, preview and splitting run on a worker thread so the
//! window stays responsive. Choices are stored in the same settings file as the Python tool.

use crate::names::{
    plan_file_names, plan_sheet_titles, safe_file_name, unique_name, validate_name_template,
    DEFAULT_NAME_TEMPLATE,
};
use crate::preview::{detect_header_rows, preview_sheet, Preview};
use crate::refs::column_letter;
use crate::settings::{load_settings, save_settings, settings_path, Settings};
use crate::split::{load_for_split, reserved_names, split_book, SplitRequest};
use crate::ui_theme::{
    self, app_icon_rgba, badge_pill, badge_pill_truncated, body, bold, card, card_sized,
    chip_button, compact_outline_button, danger_soft_button, hairline, inline_stepper, legend_pill,
    modal_dialog, outline_button, paint_checkbox, paint_spreadsheet_logo, primary_button,
    primary_cta_button, progress_bar, quiet_button, segmented_toggle, soft_button,
    spreadsheet_logo, stepper_field, truncated_galley, ModalTone, PAL,
};
use crate::xlsx::Book;
use eframe::egui::{
    self, pos2, vec2, Align, Align2, Color32, CornerRadius, CursorIcon, Frame, Id, Layout, Margin,
    Order, Rect, RichText, Sense, Stroke, StrokeKind, TextWrapMode, Ui,
};
use std::collections::{HashMap, HashSet};
use std::hash::{DefaultHasher, Hasher};
use std::io::Read;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{self, Receiver, Sender};
use std::sync::Arc;
use std::time::{Duration, Instant, SystemTime};

const SUPPORTED_EXTS: &[&str] = &["xlsx", "xlsm", "xltx", "xltm", "xls", "et"];
const SHORTCUT_OPEN: &str = if cfg!(target_os = "macos") {
    "⌘O"
} else {
    "Ctrl+O"
};
const SHORTCUT_START: &str = if cfg!(target_os = "macos") {
    "⌘Enter"
} else {
    "Ctrl+Enter"
};
const PLACEHOLDERS: &[(&str, &str)] = &[
    ("{文件名}", "源文件名（不含扩展名）"),
    ("{关键字}", "当前分组的关键字"),
    ("{序号}", "按输出顺序自动编号"),
    ("{工作表}", "当前工作表名称"),
];

type ProgressSlot = Arc<std::sync::Mutex<Option<(u32, u32, Option<String>)>>>;

#[derive(Clone, Copy, PartialEq, Eq)]
enum StatusTone {
    Idle,
    Busy,
    Success,
    Warning,
    Error,
}

/// Identifies the loaded workbook and the precise rules used for a preview.
#[derive(Clone, Debug, PartialEq, Eq)]
struct PreviewSpec {
    path: PathBuf,
    source_id: u64,
    sheet: String,
    by_columns: bool,
    leading: u32,
    key: u32,
    trailing: u32,
}

enum Job {
    Load {
        path: PathBuf,
        generation: u64,
    },
    DetectHeader {
        generation: u64,
        source_id: u64,
        sheet: String,
    },
    Preview {
        generation: u64,
        spec: PreviewSpec,
    },
    Split {
        request: SplitRequest,
        source_id: u64,
        generation: u64,
        cancel: Arc<AtomicBool>,
    },
}

enum Outcome {
    Loaded {
        generation: u64,
        sheets: Vec<String>,
        rows: u32,
        cols: u32,
        detected_header_rows: u32,
    },
    DetectedHeader {
        generation: u64,
        rows: u32,
        cols: u32,
        header_rows: u32,
    },
    Preview {
        generation: u64,
        spec: PreviewSpec,
        preview: Arc<Preview>,
    },
    SourceChanged {
        generation: u64,
    },
    Split {
        generation: u64,
        files: Vec<PathBuf>,
        warnings: Vec<String>,
        titles: Vec<String>,
    },
    Failed {
        generation: u64,
        message: String,
    },
}

/// A load is the only operation that may replace the worker's workbook.
/// Preview and split must both use this exact snapshot, even after a save in Excel.
struct Source {
    id: u64,
    path: PathBuf,
    version: FileVersion,
    book: Book,
}

#[derive(PartialEq, Eq)]
struct FileVersion {
    modified: Option<SystemTime>,
    len: u64,
    digest: u64,
}

impl FileVersion {
    fn read(path: &Path) -> std::io::Result<Self> {
        let mut file = std::fs::File::open(path)?;
        let meta = file.metadata()?;
        let mut remaining = meta.len();
        // Some volumes have coarse timestamps. Compare contents as well,
        // without holding a second copy of the workbook in memory.
        let mut hash = DefaultHasher::new();
        let mut buf = [0; 64 * 1024];
        while remaining > 0 {
            let n = remaining.min(buf.len() as u64) as usize;
            file.read_exact(&mut buf[..n])?;
            hash.write(&buf[..n]);
            remaining -= n as u64;
        }
        Ok(Self {
            modified: meta.modified().ok(),
            len: meta.len(),
            digest: hash.finish(),
        })
    }
}

impl Source {
    fn load(id: u64, path: PathBuf) -> Result<Self, String> {
        if !path.is_file() {
            return Err(format!("找不到输入文件：{}", path.display()));
        }
        let version = FileVersion::read(&path)
            .map_err(|err| format!("无法读取输入文件 {}：{err}", path.display()))?;
        let book = load_for_split(&path).map_err(|err| err.to_string())?;
        let source = Self {
            id,
            path,
            version,
            book,
        };
        if !source.unchanged() {
            return Err("读取期间源文件已更改，请重新读取。".into());
        }
        Ok(source)
    }

    fn unchanged(&self) -> bool {
        FileVersion::read(&self.path).is_ok_and(|v| v == self.version)
    }
}

pub fn run() -> eframe::Result<()> {
    let icon = app_icon_rgba(64);
    let options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default()
            .with_inner_size([1240.0, 800.0])
            .with_min_inner_size([980.0, 660.0])
            .with_title("Excel 拆表工具")
            .with_drag_and_drop(true)
            .with_icon(egui::IconData {
                rgba: icon,
                width: 64,
                height: 64,
            }),
        ..Default::default()
    };
    eframe::run_native(
        "Excel 拆表工具",
        options,
        Box::new(|cc| {
            ui_theme::configure(&cc.egui_ctx);
            Ok(Box::new(App::new()))
        }),
    )
}

struct App {
    settings_path: PathBuf,
    input: String,
    source_id: Option<u64>,
    preview_spec: Option<PreviewSpec>,
    output: String,
    output_auto: bool,
    sheets: Vec<String>,
    sheet: String,
    mode_row: bool,
    header_rows: String,
    footer_rows: String,
    key_column: String,
    header_cols: String,
    footer_cols: String,
    key_row: String,
    single: bool,
    template: String,
    last_dir: String,
    preview: Option<Arc<Preview>>,
    preview_col_widths: Vec<f32>,
    preview_scroll_x: f32,
    excluded: HashSet<String>,
    group_filter: String,
    status: String,
    status_tone: StatusTone,
    busy: bool,
    splitting: bool,
    split_generation: Option<u64>,
    plan_dirty: bool,
    cancel: Arc<AtomicBool>,
    progress: ProgressSlot,
    dialog: Option<(String, String, ModalTone)>,
    help: bool,
    ask_open: Option<PathBuf>,
    plan_text: String,
    planned_map: HashMap<String, String>,
    workbook_name: String,
    naming_error: Option<String>,
    job_tx: Sender<Job>,
    result_rx: Receiver<Outcome>,
    generation: u64,
    preview_at: Option<Instant>,
    sheet_dims: Option<(u32, u32)>,
    auto_header_note: Option<String>,
}

impl App {
    fn new() -> Self {
        let path = settings_path();
        let settings = load_settings(&path);
        let (job_tx, job_rx) = mpsc::channel::<Job>();
        let (result_tx, result_rx) = mpsc::channel::<Outcome>();
        let progress = Arc::new(std::sync::Mutex::new(None));
        let progress_worker = Arc::clone(&progress);
        std::thread::spawn(move || worker(job_rx, result_tx, progress_worker));
        Self::with_worker(path, settings, job_tx, result_rx, progress)
    }

    fn with_worker(
        path: PathBuf,
        settings: Settings,
        job_tx: Sender<Job>,
        result_rx: Receiver<Outcome>,
        progress: ProgressSlot,
    ) -> Self {
        Self {
            settings_path: path,
            input: String::new(),
            source_id: None,
            preview_spec: None,
            output: String::new(),
            output_auto: true,
            sheets: Vec::new(),
            sheet: String::new(),
            mode_row: settings.mode == "row",
            header_rows: settings.header_rows,
            footer_rows: settings.footer_rows,
            key_column: settings.key_column,
            header_cols: settings.header_cols,
            footer_cols: settings.footer_cols,
            key_row: settings.key_row,
            single: settings.output_mode == "workbook",
            template: if settings.name_template.is_empty() {
                DEFAULT_NAME_TEMPLATE.into()
            } else {
                settings.name_template
            },
            last_dir: settings.last_dir,
            preview: None,
            preview_col_widths: Vec::new(),
            preview_scroll_x: 0.0,
            excluded: HashSet::new(),
            group_filter: String::new(),
            status: "先选择或拖入 Excel 文件，界面会自动读取工作表并生成预览。".into(),
            status_tone: StatusTone::Idle,
            busy: false,
            splitting: false,
            split_generation: None,
            plan_dirty: false,
            cancel: Arc::new(AtomicBool::new(false)),
            progress,
            dialog: None,
            help: false,
            ask_open: None,
            plan_text: String::new(),
            planned_map: HashMap::new(),
            workbook_name: String::new(),
            naming_error: None,
            job_tx,
            result_rx,
            generation: 0,
            preview_at: None,
            sheet_dims: None,
            auto_header_note: None,
        }
    }

    fn remember(&self) {
        save_settings(
            &self.settings_path,
            &Settings {
                mode: if self.mode_row {
                    "row".into()
                } else {
                    "column".into()
                },
                header_rows: self.header_rows.clone(),
                footer_rows: self.footer_rows.clone(),
                key_column: self.key_column.clone(),
                header_cols: self.header_cols.clone(),
                footer_cols: self.footer_cols.clone(),
                key_row: self.key_row.clone(),
                output_mode: if self.single {
                    "workbook".into()
                } else {
                    "files".into()
                },
                name_template: self.template.clone(),
                last_dir: self.last_dir.clone(),
            },
        );
    }

    fn set_status(&mut self, msg: impl Into<String>, tone: StatusTone) {
        self.status = msg.into();
        self.status_tone = tone;
    }

    fn choose_input(&mut self) {
        let mut dialog = rfd::FileDialog::new()
            .set_title("选择待拆分的 Excel 文件")
            .add_filter("Excel 文件", SUPPORTED_EXTS);
        if !self.last_dir.is_empty() {
            dialog = dialog.set_directory(&self.last_dir);
        }
        if let Some(path) = dialog.pick_file() {
            self.set_input(path);
        }
    }

    fn invalidate_preview(&mut self) {
        // Advance immediately, before any debounce delay or parameter validation.
        // A late result from the previous job can no longer re-enable splitting.
        self.generation += 1;
        self.busy = false;
        self.preview_at = None;
        self.preview = None;
        self.preview_spec = None;
        self.preview_col_widths.clear();
        self.plan_dirty = true;
    }

    fn invalidate_source(&mut self) {
        self.invalidate_preview();
        self.source_id = None;
        self.sheets.clear();
        self.excluded.clear();
        self.group_filter.clear();
        self.preview_scroll_x = 0.0;
        self.sheet_dims = None;
        self.auto_header_note = None;
    }

    fn set_input(&mut self, path: PathBuf) {
        self.last_dir = path
            .parent()
            .map(|dir| dir.display().to_string())
            .unwrap_or_default();
        if self.output_auto || self.output.trim().is_empty() {
            let auto = path.parent().unwrap_or(Path::new(".")).join("split_output");
            self.output = auto.display().to_string();
            self.output_auto = true;
        }
        self.invalidate_source();
        self.input = path.display().to_string();
        self.busy = true;
        self.set_status("正在读取工作簿……", StatusTone::Busy);
        let _ = self.job_tx.send(Job::Load {
            path,
            generation: self.generation,
        });
    }

    fn choose_output(&mut self) {
        let start = if self.output.trim().is_empty() {
            self.last_dir.clone()
        } else {
            self.output.clone()
        };
        let mut dialog = rfd::FileDialog::new().set_title("选择输出目录");
        if !start.is_empty() {
            dialog = dialog.set_directory(start);
        }
        if let Some(path) = dialog.pick_folder() {
            self.output = path.display().to_string();
            self.output_auto = false;
            self.plan_dirty = true;
        }
    }

    fn open_output_dir(&mut self) {
        let trimmed = self.output.trim();
        if trimmed.is_empty() {
            self.dialog = Some((
                "输出目录".into(),
                "请先选择 Excel 文件或设置输出目录。".into(),
                ModalTone::Info,
            ));
            return;
        }
        let path = PathBuf::from(trimmed);
        if path.is_dir() {
            Self::open_dir(&path);
        } else {
            self.dialog = Some((
                "输出目录尚未创建".into(),
                format!(
                    "目录尚不存在：\n{}\n\n开始拆分后会自动创建。",
                    path.display()
                ),
                ModalTone::Info,
            ));
        }
    }

    fn request_detect_header(&mut self) {
        let Some(source_id) = self.source_id else {
            return;
        };
        if self.sheet.is_empty() || self.splitting {
            return;
        }
        self.invalidate_preview();
        self.busy = true;
        self.set_status("正在自动识别表头行数……", StatusTone::Busy);
        let _ = self.job_tx.send(Job::DetectHeader {
            generation: self.generation,
            source_id,
            sheet: self.sheet.clone(),
        });
    }

    fn apply_detected_header(&mut self, rows: u32, cols: u32, detected: u32) {
        self.header_rows = detected.to_string();
        let footer = self.footer_rows.trim().parse::<u32>().unwrap_or(0);
        if rows > 0 && detected.saturating_add(footer) >= rows {
            self.footer_rows = "0".into();
        }
        let key = self.key_column.trim().parse::<u32>().unwrap_or(1);
        if cols > 0 && (key == 0 || key > cols) {
            self.key_column = "1".into();
        }
        self.auto_header_note = Some(if detected == 0 {
            "已自动识别：首行即为数据（表头 0 行，可手动调整）".into()
        } else {
            format!("已自动识别表头：前 {detected} 行（可手动调整）")
        });
    }

    fn queue_preview(&mut self) {
        if self.source_id.is_none() || self.sheet.is_empty() || self.splitting {
            return;
        }
        self.invalidate_preview();
        self.busy = true;
        self.set_status("正在更新预览……", StatusTone::Busy);
        self.preview_at = Some(Instant::now() + Duration::from_millis(260));
    }

    fn current_spec(&self) -> Option<PreviewSpec> {
        let (leading, trailing, key) = self.numbers()?;
        Some(PreviewSpec {
            path: PathBuf::from(&self.input),
            source_id: self.source_id?,
            sheet: self.sheet.clone(),
            by_columns: self.mode_row,
            leading,
            key,
            trailing,
        })
    }

    fn send_preview(&mut self) {
        self.invalidate_preview();
        let Some(spec) = self.current_spec() else {
            self.set_status(
                "拆分参数必须填写非负整数（关键列/行须 ≥ 1）。",
                StatusTone::Error,
            );
            return;
        };
        self.busy = true;
        self.set_status("正在生成预览……", StatusTone::Busy);
        let _ = self.job_tx.send(Job::Preview {
            generation: self.generation,
            spec,
        });
    }

    fn numbers(&self) -> Option<(u32, u32, u32)> {
        let (leading, trailing, key) = if self.mode_row {
            (&self.header_cols, &self.footer_cols, &self.key_row)
        } else {
            (&self.header_rows, &self.footer_rows, &self.key_column)
        };
        Some((
            leading.trim().parse().ok()?,
            trailing.trim().parse().ok()?,
            key.trim().parse().ok()?,
        ))
    }

    fn selected_names(&self) -> Vec<String> {
        self.preview
            .as_ref()
            .map(|preview| {
                preview
                    .split_objects
                    .iter()
                    .filter(|(name, _)| !self.excluded.contains(name))
                    .map(|(name, _)| name.clone())
                    .collect()
            })
            .unwrap_or_default()
    }

    fn is_ready(&self) -> bool {
        !self.splitting
            && !self.busy
            && !self.input.trim().is_empty()
            && self.naming_error.is_none()
            && self.preview_at.is_none()
            && self.preview_spec.is_some()
            && self.preview_spec == self.current_spec()
            && self.preview.as_ref().is_some_and(|preview| {
                preview
                    .split_objects
                    .iter()
                    .any(|(name, _)| !self.excluded.contains(name))
            })
    }

    fn refresh_plan(&mut self) {
        let Some(preview) = &self.preview else {
            self.plan_text.clear();
            self.workbook_name.clear();
            self.planned_map.clear();
            if self.single {
                self.naming_error = None;
            } else {
                self.naming_error = validate_name_template(&self.template)
                    .err()
                    .map(|e| e.to_string());
            }
            return;
        };
        let selected = self.selected_names();
        let stem = Path::new(&self.input)
            .file_stem()
            .and_then(|s| s.to_str())
            .unwrap_or("源文件名");
        let reserved = reserved_names(Path::new(&self.output), Path::new(&self.input))
            .unwrap_or_else(|_| {
                let mut names = HashSet::new();
                if let Some(name) = Path::new(&self.input).file_name() {
                    names.insert(name.to_string_lossy().to_lowercase());
                }
                names
            });
        self.planned_map.clear();
        if self.single {
            let safe = safe_file_name(stem, 80);
            let mut used = reserved.iter().cloned().collect::<HashSet<_>>();
            self.workbook_name = unique_name(&format!("{safe}_拆分"), &mut used, ".xlsx");
            let titles = plan_sheet_titles(&selected);
            for (name, title) in selected.iter().cloned().zip(titles) {
                self.planned_map.insert(name, title);
            }
            self.naming_error = None;
        } else if let Err(err) = validate_name_template(&self.template) {
            self.naming_error = Some(err.to_string());
        } else {
            self.naming_error = None;
            let planned_files = plan_file_names(
                &self.template,
                stem,
                &preview.sheet_title,
                &selected,
                reserved.iter().cloned(),
            )
            .unwrap_or_default();
            for (file, name) in planned_files.into_iter().zip(selected.iter().cloned()) {
                self.planned_map.insert(name, file);
            }
        }
        let count = selected.len();
        self.plan_text = if preview.split_objects.is_empty() {
            String::new()
        } else if count == 0 {
            "未选择拆分对象".into()
        } else if self.single {
            format!("将生成 1 个工作簿（{} 个工作表）", format_num(count as u64))
        } else {
            format!("将生成 {} 个文件", format_num(count as u64))
        };
    }

    fn start_split(&mut self) {
        if !self.is_ready() {
            return;
        }
        let Some(spec) = self.preview_spec.clone() else {
            return;
        };
        let groups = (!self.excluded.is_empty()).then(|| self.selected_names());
        self.cancel.store(false, Ordering::Relaxed);
        if let Ok(mut slot) = self.progress.lock() {
            *slot = None;
        }
        self.splitting = true;
        self.busy = true;
        self.generation += 1;
        self.split_generation = Some(self.generation);
        self.set_status("正在准备拆分……", StatusTone::Busy);
        let cancel = Arc::clone(&self.cancel);
        let _ = self.job_tx.send(Job::Split {
            generation: self.generation,
            cancel,
            source_id: spec.source_id,
            request: SplitRequest {
                input: spec.path,
                sheet: Some(spec.sheet),
                by_columns: spec.by_columns,
                leading: spec.leading,
                key: spec.key,
                trailing: spec.trailing,
                output_dir: Some(PathBuf::from(self.output.trim()))
                    .filter(|path| !path.as_os_str().is_empty()),
                groups,
                name_template: Some(self.template.clone()),
                single_workbook: self.single,
            },
        });
    }

    fn cancel_split(&mut self) {
        if self.splitting {
            self.cancel.store(true, Ordering::Relaxed);
            self.set_status("正在取消，当前步骤完成后停止……", StatusTone::Warning);
        }
    }

    fn open_dir(path: &Path) {
        let mut command = if cfg!(windows) {
            let mut command = std::process::Command::new("explorer");
            command.arg(path);
            command
        } else if cfg!(target_os = "macos") {
            let mut command = std::process::Command::new("open");
            command.arg(path);
            command
        } else {
            let mut command = std::process::Command::new("xdg-open");
            command.arg(path);
            command
        };
        let _ = command.spawn();
    }

    fn poll(&mut self, ctx: &egui::Context) {
        if self.busy || self.splitting {
            ctx.request_repaint_after(Duration::from_millis(75));
        }
        if let Some(deadline) = self.preview_at {
            if Instant::now() >= deadline && !self.splitting {
                self.send_preview();
            } else {
                ctx.request_repaint_after(Duration::from_millis(50));
            }
        }
        while let Ok(outcome) = self.result_rx.try_recv() {
            match outcome {
                Outcome::Loaded {
                    generation,
                    sheets,
                    rows,
                    cols,
                    detected_header_rows,
                } if generation == self.generation => {
                    self.busy = false;
                    self.source_id = Some(generation);
                    self.sheets = sheets;
                    let picked_first = !self.sheets.iter().any(|name| name == &self.sheet);
                    if picked_first {
                        self.sheet = self.sheets.first().cloned().unwrap_or_default();
                    }
                    self.sheet_dims = Some((rows, cols));
                    if !self.mode_row {
                        if picked_first
                            || self.sheet == self.sheets.first().cloned().unwrap_or_default()
                        {
                            self.apply_detected_header(rows, cols, detected_header_rows);
                            self.send_preview();
                        } else {
                            self.request_detect_header();
                        }
                    } else {
                        self.send_preview();
                    }
                }
                Outcome::DetectedHeader {
                    generation,
                    rows,
                    cols,
                    header_rows,
                } if generation == self.generation => {
                    self.busy = false;
                    self.sheet_dims = Some((rows, cols));
                    if !self.mode_row {
                        self.apply_detected_header(rows, cols, header_rows);
                    }
                    self.send_preview();
                }
                Outcome::Preview {
                    generation,
                    spec,
                    preview,
                } if generation == self.generation => {
                    self.busy = false;
                    if self.current_spec().as_ref() != Some(&spec) {
                        self.queue_preview();
                        continue;
                    }
                    self.preview_spec = Some(spec);
                    self.sheet_dims = Some((preview.max_row, preview.max_column));
                    let names: HashSet<String> = preview
                        .split_objects
                        .iter()
                        .map(|(name, _)| name.clone())
                        .collect();
                    self.excluded.retain(|name| names.contains(name));
                    let unit = if self.mode_row { "列" } else { "行" };
                    let blank_text = if preview.blank_group.is_some() {
                        "（含空白关键字分组）"
                    } else {
                        ""
                    };
                    self.set_status(
                        format!(
                            "共 {} {unit}数据，分为 {} 组{blank_text}。预览只展示部分行列，拆分时处理整张工作表。",
                            format_num(u64::from(preview.data_count)),
                            format_num(preview.split_objects.len() as u64)
                        ),
                        StatusTone::Success,
                    );
                    self.preview_col_widths = estimate_col_widths(&preview);
                    self.preview = Some(preview);
                    self.plan_dirty = true;
                }
                Outcome::Split {
                    generation,
                    files,
                    warnings,
                    titles,
                } => {
                    if self.split_generation == Some(generation) || self.split_generation.is_none()
                    {
                        self.splitting = false;
                        self.split_generation = None;
                    }
                    if generation == self.generation {
                        self.busy = false;
                        self.remember();
                        self.plan_dirty = true;
                        let parent = files
                            .first()
                            .and_then(|path| path.parent())
                            .map(Path::to_path_buf);
                        let summary = if self.single {
                            format!(
                                "已生成工作簿 {}（{} 个工作表）",
                                files
                                    .first()
                                    .and_then(|path| path.file_name())
                                    .map(|n| n.to_string_lossy().to_string())
                                    .unwrap_or_default(),
                                format_num(titles.len() as u64)
                            )
                        } else {
                            format!("已生成 {} 个文件", format_num(files.len() as u64))
                        };
                        let tone = if warnings.is_empty() {
                            self.set_status(format!("{summary}。"), StatusTone::Success);
                            ModalTone::Success
                        } else {
                            self.set_status(
                                format!(
                                    "{summary}，其中 {} 处公式含引用错误，请核对。",
                                    warnings.len()
                                ),
                                StatusTone::Warning,
                            );
                            ModalTone::Warning
                        };
                        let mut message =
                            format!("{summary}。\n公式将在 Excel / WPS 打开时自动重算。");
                        if !warnings.is_empty() {
                            message.push_str("\n\n需要核对的公式：\n");
                            message.push_str(
                                &warnings
                                    .iter()
                                    .take(10)
                                    .cloned()
                                    .collect::<Vec<_>>()
                                    .join("\n"),
                            );
                            if warnings.len() > 10 {
                                message.push_str(&format!("\n……另有 {} 处", warnings.len() - 10));
                            }
                        }
                        self.dialog = Some(("拆分完成".into(), message, tone));
                        self.ask_open = parent;
                    }
                }
                Outcome::SourceChanged { generation } if generation == self.generation => {
                    self.splitting = false;
                    self.split_generation = None;
                    self.invalidate_source();
                    let message =
                        "源文件已更改或无法读取。请按 F5 重新读取，确认预览和分组后再拆分。";
                    self.set_status(message, StatusTone::Warning);
                    self.dialog = Some(("需要重新读取".into(), message.into(), ModalTone::Warning));
                }
                Outcome::Failed {
                    generation,
                    message,
                } => {
                    let was_split = self.split_generation == Some(generation);
                    if was_split {
                        self.splitting = false;
                        self.split_generation = None;
                    }
                    if generation == self.generation {
                        self.busy = false;
                        if message.contains("已取消") {
                            self.set_status(message, StatusTone::Warning);
                        } else if was_split {
                            self.set_status(format!("拆分失败：{message}"), StatusTone::Error);
                            self.dialog = Some(("拆分失败".into(), message, ModalTone::Danger));
                        } else {
                            self.set_status(format!("读取失败：{message}"), StatusTone::Error);
                            self.invalidate_preview();
                            self.dialog = Some(("读取失败".into(), message, ModalTone::Danger));
                        }
                    }
                }
                _ => {}
            }
        }
        if self.plan_dirty {
            self.plan_dirty = false;
            self.refresh_plan();
        }
        if self.splitting {
            let progress_snapshot = self.progress.lock().ok().and_then(|slot| slot.clone());
            if let Some((done, total, name)) = progress_snapshot {
                let msg = match name {
                    Some(name) => format!("正在生成 {}/{}：{name}", done + 1, total),
                    None => "正在写入输出文件……".into(),
                };
                self.set_status(msg, StatusTone::Busy);
            }
        }
    }

    fn handle_drag_and_drop(&mut self, ctx: &egui::Context) {
        if self.splitting {
            return;
        }
        let dropped: Vec<PathBuf> = ctx.input(|i| {
            i.raw
                .dropped_files
                .iter()
                .filter_map(|f| f.path.clone())
                .collect()
        });
        if let Some(path) = dropped.into_iter().find(|p| is_supported_excel(p)) {
            self.set_input(path);
        }

        let hovering_excel = ctx.input(|i| {
            !i.raw.hovered_files.is_empty()
                && i.raw
                    .hovered_files
                    .iter()
                    .all(|f| f.path.as_ref().is_none_or(|p| is_supported_excel(p)))
        });
        if hovering_excel {
            let screen = ctx.screen_rect();
            egui::Area::new(Id::new("drop-overlay"))
                .order(Order::Foreground)
                .fixed_pos(screen.min)
                .show(ctx, |ui| {
                    let painter = ui.painter();
                    painter.rect_filled(
                        screen,
                        0,
                        Color32::from_rgba_unmultiplied(37, 99, 235, 24),
                    );
                    let inner = screen.shrink(18.0);
                    painter.rect(
                        inner,
                        14,
                        Color32::from_rgba_unmultiplied(239, 246, 255, 220),
                        Stroke::new(2.0_f32, PAL.accent),
                        StrokeKind::Inside,
                    );
                    let c = inner.center();
                    paint_spreadsheet_logo(
                        painter,
                        Rect::from_center_size(c - vec2(0.0, 28.0), vec2(48.0, 48.0)),
                    );
                    painter.text(
                        c + vec2(0.0, 18.0),
                        Align2::CENTER_CENTER,
                        "松开鼠标以载入 Excel 文件",
                        bold(18.0),
                        PAL.accent,
                    );
                    painter.text(
                        c + vec2(0.0, 42.0),
                        Align2::CENTER_CENTER,
                        "支持 .xlsx · .xlsm · .xls · .et",
                        body(13.0),
                        PAL.muted,
                    );
                });
        }
    }

    fn shortcuts(&mut self, ctx: &egui::Context) -> bool {
        let mut open = false;
        let mut reload = false;
        let mut start = false;
        let mut esc = false;
        ctx.input_mut(|input| {
            open = input.consume_key(egui::Modifiers::COMMAND, egui::Key::O);
            reload = input.key_pressed(egui::Key::F5);
            start = input.consume_key(egui::Modifiers::COMMAND, egui::Key::Enter);
            esc = input.key_pressed(egui::Key::Escape);
        });
        if esc {
            if self.help {
                self.help = false;
                return false;
            }
            if self.dialog.is_some() {
                self.dialog = None;
                self.ask_open = None;
                return false;
            }
            if self.splitting {
                self.cancel_split();
                return false;
            }
        }
        if self.help || self.dialog.is_some() {
            return false;
        }
        if open && !self.splitting {
            self.choose_input();
        }
        if reload && !self.splitting && !self.input.trim().is_empty() {
            self.set_input(PathBuf::from(self.input.trim()));
        }
        start
    }
}

impl eframe::App for App {
    fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        self.poll(ctx);
        let mut start = self.shortcuts(ctx);
        self.handle_drag_and_drop(ctx);

        // Top App Bar (54px white surface + 1px bottom border)
        egui::TopBottomPanel::top("top-bar")
            .exact_height(54.0)
            .frame(
                Frame::new()
                    .fill(PAL.surface)
                    .inner_margin(Margin::symmetric(16, 0))
                    .stroke(Stroke::NONE),
            )
            .show(ctx, |ui| {
                self.top_bar(ui);
                let rect = ui.max_rect();
                ui.painter().hline(
                    (rect.left() - 16.0)..=(rect.right() + 16.0),
                    rect.bottom(),
                    Stroke::new(1.0_f32, PAL.border),
                );
            });

        // Bottom Status & Action Bar (60px white surface + 1px top border)
        egui::TopBottomPanel::bottom("bottom-bar")
            .exact_height(60.0)
            .frame(
                Frame::new()
                    .fill(PAL.surface)
                    .inner_margin(Margin::symmetric(16, 0))
                    .stroke(Stroke::NONE),
            )
            .show(ctx, |ui| {
                let rect = ui.max_rect();
                ui.painter().hline(
                    (rect.left() - 16.0)..=(rect.right() + 16.0),
                    rect.top(),
                    Stroke::new(1.0_f32, PAL.border),
                );
                self.status_bar(ui, &mut start);
            });

        // Left Configuration Sidebar (328px on #F1F5F9 canvas)
        egui::SidePanel::left("sidebar")
            .exact_width(328.0)
            .resizable(false)
            .frame(
                Frame::new()
                    .fill(PAL.bg)
                    .inner_margin(Margin {
                        left: 12,
                        right: 6,
                        top: 12,
                        bottom: 12,
                    })
                    .stroke(Stroke::NONE),
            )
            .show(ctx, |ui| {
                egui::ScrollArea::vertical()
                    .id_salt("sidebar-scroll")
                    .auto_shrink([false, false])
                    .show(ui, |ui| {
                        ui.add_enabled_ui(!self.splitting, |ui| {
                            self.sidebar(ui);
                        });
                    });
            });

        // Right Main Workspace (two well-proportioned white cards)
        egui::CentralPanel::default()
            .frame(
                Frame::new()
                    .fill(PAL.bg)
                    .inner_margin(Margin {
                        left: 6,
                        right: 12,
                        top: 12,
                        bottom: 12,
                    })
                    .stroke(Stroke::NONE),
            )
            .show(ctx, |ui| {
                ui.add_enabled_ui(!self.splitting, |ui| {
                    self.workspace(ui);
                });
            });

        if self.plan_dirty {
            self.plan_dirty = false;
            self.refresh_plan();
        }
        // A paste and the start shortcut can arrive in the same frame.
        if start && !self.splitting {
            if self.source_id.is_none() && !self.busy && !self.input.trim().is_empty() {
                self.set_input(PathBuf::from(self.input.trim()));
            } else {
                self.start_split();
            }
        }
        self.dialogs(ctx);
    }

    fn on_exit(&mut self, _gl: Option<&eframe::glow::Context>) {
        self.remember();
    }
}

impl App {
    fn top_bar(&mut self, ui: &mut Ui) {
        let full_h = ui.available_height();
        ui.allocate_ui_with_layout(
            vec2(ui.available_width(), full_h),
            Layout::left_to_right(Align::Center),
            |ui| {
                ui.spacing_mut().item_spacing.x = 10.0;
                spreadsheet_logo(ui, 28.0);
                ui.label(
                    RichText::new("Excel 拆表工具")
                        .font(bold(16.5))
                        .color(PAL.text),
                );

                let file_name = Path::new(self.input.trim())
                    .file_name()
                    .map(|n| n.to_string_lossy().to_string())
                    .filter(|s| !s.is_empty());

                if let Some(name) = file_name {
                    let pill = badge_pill_truncated(ui, &name, PAL.accent, PAL.accent_soft, 220.0);
                    pill.on_hover_text(self.input.trim());

                    if let Some((rows, cols)) = self.sheet_dims {
                        let dims = format!(
                            "{} 行 × {} 列",
                            format_num(u64::from(rows)),
                            format_num(u64::from(cols))
                        );
                        badge_pill(ui, &dims, PAL.text_2, PAL.subtle);
                    }
                } else {
                    ui.label(
                        RichText::new("按关键列/行拆分工作表 · 保留原表格式、公式与合并单元格")
                            .font(body(12.5))
                            .color(PAL.muted),
                    );
                }

                ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                    ui.spacing_mut().item_spacing.x = 8.0;
                    if quiet_button(ui, "使用说明", true).clicked() {
                        self.help = true;
                    }
                    let can_reload = !self.splitting && !self.input.trim().is_empty();
                    if outline_button(ui, "重新读取", can_reload)
                        .on_hover_text("重新读取文件（F5）。在 Excel/WPS 中保存修改后使用。")
                        .clicked()
                    {
                        self.set_input(PathBuf::from(self.input.trim()));
                    }
                    if soft_button(ui, "选择文件", !self.splitting)
                        .on_hover_text(format!("打开 Excel 文件（{SHORTCUT_OPEN}）"))
                        .clicked()
                    {
                        self.choose_input();
                    }
                });
            },
        );
    }

    fn sidebar(&mut self, ui: &mut Ui) {
        ui.spacing_mut().item_spacing.y = 10.0;
        self.card_source(ui);
        ui.add_enabled_ui(self.source_id.is_some() || !self.busy, |ui| {
            self.card_rules(ui)
        });
        self.card_output(ui);
        ui.add_space(4.0);
    }

    fn card_source(&mut self, ui: &mut Ui) {
        card(ui, |ui| {
            ui.spacing_mut().item_spacing.y = 8.0;
            ui.label(
                RichText::new("源文件与工作表")
                    .font(bold(14.5))
                    .color(PAL.text),
            );

            // Source file row
            ui.vertical(|ui| {
                ui.spacing_mut().item_spacing.y = 4.0;
                ui.label(RichText::new("源文件").font(body(12.5)).color(PAL.text_2));
                let row_w = ui.available_width();
                let btn_w = 54.0;
                let edit_w = (row_w - btn_w - 6.0).max(120.0);
                ui.horizontal(|ui| {
                    ui.spacing_mut().item_spacing.x = 6.0;
                    let resp = ui.add_sized(
                        vec2(edit_w, 28.0),
                        egui::TextEdit::singleline(&mut self.input)
                            .hint_text("选择或拖入 Excel 文件…")
                            .font(body(12.5)),
                    );
                    if resp.changed() {
                        self.invalidate_source();
                        self.set_status("按 Enter 读取源文件并生成预览。", StatusTone::Idle);
                    }
                    let enter_pressed =
                        resp.lost_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter));
                    let focus_left_valid =
                        resp.lost_focus() && self.source_id.is_none() && !self.busy;
                    if enter_pressed || focus_left_valid {
                        let path = PathBuf::from(self.input.trim());
                        if path.is_file() {
                            self.set_input(path);
                        }
                    }
                    if !self.input.trim().is_empty() {
                        resp.on_hover_text(self.input.trim());
                    }
                    if compact_outline_button(ui, "浏览", true).clicked() {
                        self.choose_input();
                    }
                });
            });

            // Sheet selector
            ui.vertical(|ui| {
                ui.spacing_mut().item_spacing.y = 4.0;
                ui.label(RichText::new("工作表").font(body(12.5)).color(PAL.text_2));
                let before = self.sheet.clone();
                let selected_label = if self.source_id.is_none() || self.sheet.is_empty() {
                    "请先选择文件"
                } else {
                    self.sheet.as_str()
                };
                egui::ComboBox::from_id_salt("sheet-combo")
                    .width(ui.available_width())
                    .selected_text(RichText::new(selected_label).font(body(13.0)).color(
                        if self.sheet.is_empty() {
                            PAL.faint
                        } else {
                            PAL.text
                        },
                    ))
                    .show_ui(ui, |ui| {
                        for name in self.sheets.clone() {
                            ui.selectable_value(&mut self.sheet, name.clone(), name);
                        }
                    });
                if before != self.sheet {
                    self.excluded.clear();
                    self.group_filter.clear();
                    self.auto_header_note = None;
                    if !self.mode_row {
                        self.request_detect_header();
                    } else {
                        self.queue_preview();
                    }
                }
            });

            // Helpful summary / drag-drop hint
            let hint = if self.sheets.is_empty() {
                "支持 .xlsx / .xlsm / .xls / .et，可直接拖入窗口".to_string()
            } else {
                format!("共 {} 个工作表 · 拖入新文件可直接切换", self.sheets.len())
            };
            ui.label(RichText::new(hint).font(body(11.5)).color(PAL.muted));
        });
    }

    fn card_rules(&mut self, ui: &mut Ui) {
        card(ui, |ui| {
            ui.spacing_mut().item_spacing.y = 9.0;
            ui.horizontal(|ui| {
                ui.label(RichText::new("拆分规则").font(bold(14.5)).color(PAL.text));
                if !self.mode_row {
                    ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                        let can_detect = self.source_id.is_some() && !self.sheet.is_empty();
                        if quiet_button(ui, "自动识别表头", can_detect)
                            .on_hover_text("根据合并标题、多行表头和数据起始行自动推算表头行数")
                            .clicked()
                        {
                            self.request_detect_header();
                        }
                    });
                }
            });

            if segmented_toggle(ui, "split-mode", &mut self.mode_row, "按列拆行", "按行拆列")
            {
                self.excluded.clear();
                self.group_filter.clear();
                if !self.mode_row && !self.input.trim().is_empty() && !self.sheet.is_empty() {
                    self.request_detect_header();
                } else {
                    self.queue_preview();
                }
            }

            ui.label(
                RichText::new(if self.mode_row {
                    "按关键行内容分组拆列，左右固定列复制到每份输出。"
                } else {
                    "按关键列内容分组拆行，表头和表尾复制到每份输出。"
                })
                .font(body(12.0))
                .color(PAL.muted),
            );

            let mut changed = false;
            let half_w = ((ui.available_width() - 10.0) / 2.0).max(110.0);

            if self.mode_row {
                ui.horizontal(|ui| {
                    ui.spacing_mut().item_spacing.x = 10.0;
                    ui.allocate_ui(vec2(half_w, 52.0), |ui| {
                        changed |= stepper_field(
                            ui,
                            "header-cols",
                            "左侧固定列",
                            &mut self.header_cols,
                            0,
                            "每个输出文件左侧都会保留的固定列，如项目名称。可为 0。",
                        );
                    });
                    ui.allocate_ui(vec2(half_w, 52.0), |ui| {
                        changed |= stepper_field(
                            ui,
                            "footer-cols",
                            "右侧固定列",
                            &mut self.footer_cols,
                            0,
                            "每个输出文件右侧都会保留的固定列，如合计列。可为 0。",
                        );
                    });
                });

                ui.vertical(|ui| {
                    ui.spacing_mut().item_spacing.y = 5.0;
                    ui.horizontal(|ui| {
                        ui.label(RichText::new("关键行").font(body(12.5)).color(PAL.text_2));
                        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                            changed |= inline_stepper(
                                ui,
                                "key-row",
                                &mut self.key_row,
                                1,
                                "按这一行的内容分组：内容相同的数据列输出到同一份结果。也可单击预览表格的行选择。",
                            );
                        });
                    });
                    let selected_text = self
                        .preview
                        .as_ref()
                        .and_then(|p| {
                            p.key_choices
                                .iter()
                                .find(|(row, _)| row.to_string() == self.key_row.trim())
                                .map(|(_, label)| label.clone())
                        })
                        .unwrap_or_else(|| format!("第 {} 行", self.key_row.trim()));
                    let before = self.key_row.clone();
                    egui::ComboBox::from_id_salt("key-row-combo")
                        .width(ui.available_width())
                        .selected_text(RichText::new(selected_text).font(body(12.5)))
                        .show_ui(ui, |ui| {
                            if let Some(preview) = &self.preview {
                                for (row, label) in preview.key_choices.clone() {
                                    ui.selectable_value(&mut self.key_row, row.to_string(), label);
                                }
                            } else {
                                ui.label(
                                    RichText::new("读取文件后可按行内容选择")
                                        .font(body(12.0))
                                        .color(PAL.muted),
                                );
                            }
                        });
                    changed |= before != self.key_row;
                    ui.label(
                        RichText::new("提示：单击预览表格中的行可直接设为关键行")
                            .font(body(11.5))
                            .color(PAL.muted),
                    );
                });
            } else {
                let mut header_edited = false;
                ui.horizontal(|ui| {
                    ui.spacing_mut().item_spacing.x = 10.0;
                    ui.allocate_ui(vec2(half_w, 52.0), |ui| {
                        header_edited = stepper_field(
                            ui,
                            "header-rows",
                            "表头行数",
                            &mut self.header_rows,
                            0,
                            "每个输出文件顶部都会保留的固定行，如标题、列名。可为 0。",
                        );
                        changed |= header_edited;
                    });
                    ui.allocate_ui(vec2(half_w, 52.0), |ui| {
                        changed |= stepper_field(
                            ui,
                            "footer-rows",
                            "表尾行数",
                            &mut self.footer_rows,
                            0,
                            "每个输出文件底部都会保留的固定行，如合计、签字栏。可为 0。",
                        );
                    });
                });
                if header_edited {
                    self.auto_header_note = None;
                }
                if let Some(note) = &self.auto_header_note {
                    ui.label(
                        RichText::new(format!("✓ {note}"))
                            .font(body(11.5))
                            .color(PAL.accent),
                    );
                }

                ui.vertical(|ui| {
                    ui.spacing_mut().item_spacing.y = 5.0;
                    ui.horizontal(|ui| {
                        ui.label(RichText::new("关键列").font(body(12.5)).color(PAL.text_2));
                        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                            changed |= inline_stepper(
                                ui,
                                "key-col",
                                &mut self.key_column,
                                1,
                                "按这一列的内容分组：内容相同的数据行输出到同一份结果。也可单击预览表格列头选择。",
                            );
                        });
                    });
                    let selected_text = self
                        .preview
                        .as_ref()
                        .and_then(|p| {
                            p.key_choices
                                .iter()
                                .find(|(col, _)| col.to_string() == self.key_column.trim())
                                .map(|(_, label)| label.clone())
                        })
                        .unwrap_or_else(|| {
                            self.key_column
                                .trim()
                                .parse::<u32>()
                                .ok()
                                .filter(|&c| c >= 1)
                                .map(|c| format!("{} 列（第 {c} 列）", column_letter(c)))
                                .unwrap_or_else(|| "按列内容选择".into())
                        });
                    let before = self.key_column.clone();
                    egui::ComboBox::from_id_salt("key-col-combo")
                        .width(ui.available_width())
                        .selected_text(RichText::new(selected_text).font(body(12.5)))
                        .show_ui(ui, |ui| {
                            if let Some(preview) = &self.preview {
                                for (col, label) in preview.key_choices.clone() {
                                    ui.selectable_value(
                                        &mut self.key_column,
                                        col.to_string(),
                                        label,
                                    );
                                }
                            } else {
                                ui.label(
                                    RichText::new("读取文件后可按列标题选择")
                                        .font(body(12.0))
                                        .color(PAL.muted),
                                );
                            }
                        });
                    changed |= before != self.key_column;
                    ui.label(
                        RichText::new("提示：单击预览表格列头可直接设为关键列")
                            .font(body(11.5))
                            .color(PAL.muted),
                    );
                });
            }

            if changed {
                self.queue_preview();
            }
        });
    }

    fn card_output(&mut self, ui: &mut Ui) {
        card(ui, |ui| {
            ui.spacing_mut().item_spacing.y = 9.0;
            ui.label(RichText::new("输出设置").font(bold(14.5)).color(PAL.text));

            if segmented_toggle(
                ui,
                "output-mode",
                &mut self.single,
                "每组单独文件",
                "合并为一个工作簿",
            ) {
                self.plan_dirty = true;
            }

            // Output directory
            ui.vertical(|ui| {
                ui.spacing_mut().item_spacing.y = 4.0;
                ui.label(RichText::new("输出目录").font(body(12.5)).color(PAL.text_2));
                let row_w = ui.available_width();
                let buttons_w = 48.0 * 2.0 + 4.0;
                let edit_w = (row_w - buttons_w - 6.0).max(100.0);
                ui.horizontal(|ui| {
                    ui.spacing_mut().item_spacing.x = 4.0;
                    let before = self.output.clone();
                    let resp = ui.add_sized(
                        vec2(edit_w, 28.0),
                        egui::TextEdit::singleline(&mut self.output)
                            .hint_text("默认：源文件旁 split_output")
                            .font(body(12.5)),
                    );
                    if before != self.output {
                        self.output_auto = false;
                        self.plan_dirty = true;
                    }
                    if !self.output.trim().is_empty() {
                        resp.on_hover_text(self.output.trim());
                    }
                    if compact_outline_button(ui, "浏览", true)
                        .on_hover_text("选择输出文件夹")
                        .clicked()
                    {
                        self.choose_output();
                    }
                    if compact_outline_button(ui, "打开", true)
                        .on_hover_text("在文件管理器中打开输出目录")
                        .clicked()
                    {
                        self.open_output_dir();
                    }
                });
            });

            if self.single {
                Frame::new()
                    .fill(PAL.accent_soft)
                    .corner_radius(CornerRadius::same(8))
                    .inner_margin(Margin::symmetric(10, 8))
                    .show(ui, |ui| {
                        ui.set_width(ui.available_width());
                        let name = if self.workbook_name.is_empty() {
                            "源文件名_拆分.xlsx".to_string()
                        } else {
                            self.workbook_name.clone()
                        };
                        ui.label(
                            RichText::new(format!("输出文件：{name}"))
                                .font(bold(12.0))
                                .color(PAL.accent),
                        );
                        ui.label(
                            RichText::new("每个勾选的分组将作为一个独立工作表写入同一文件。")
                                .font(body(11.5))
                                .color(PAL.text_2),
                        );
                    });
            } else {
                ui.vertical(|ui| {
                    ui.spacing_mut().item_spacing.y = 5.0;
                    ui.label(RichText::new("文件命名规则").font(body(12.5)).color(PAL.text_2));
                    let before = self.template.clone();
                    let resp = ui.add_sized(
                        vec2(ui.available_width(), 28.0),
                        egui::TextEdit::singleline(&mut self.template)
                            .hint_text(DEFAULT_NAME_TEMPLATE)
                            .font(body(12.5)),
                    );
                    resp.on_hover_text(
                        "支持占位符：{文件名}、{关键字}、{序号}、{工作表}；点击下方标签可快速追加。",
                    );
                    if before != self.template {
                        self.plan_dirty = true;
                    }
                    ui.horizontal_wrapped(|ui| {
                        ui.spacing_mut().item_spacing = vec2(5.0, 4.0);
                        for &(token, desc) in PLACEHOLDERS {
                            if chip_button(ui, token)
                                .on_hover_text(format!("点击插入：{desc}"))
                                .clicked()
                            {
                                self.template.push_str(token);
                                self.plan_dirty = true;
                            }
                        }
                    });
                    if let Some(error) = &self.naming_error {
                        ui.label(RichText::new(error).font(body(12.0)).color(PAL.danger));
                    }
                });
            }

            hairline(ui);

            // Safety assurance notes
            ui.vertical(|ui| {
                ui.spacing_mut().item_spacing.y = 3.0;
                for note in [
                    "✓ 只读取源文件，绝不修改原表",
                    "✓ 空白关键字独立成组，不会遗漏",
                    "✓ 可随时取消，失败自动清理半成品",
                ] {
                    ui.label(RichText::new(note).font(body(11.5)).color(PAL.success));
                }
            });
        });
    }

    fn workspace(&mut self, ui: &mut Ui) {
        let total_h = ui.available_height();
        let gap = 10.0;
        let top_h = ((total_h - gap) * 0.52).max(200.0);
        let bottom_h = (total_h - gap - top_h).max(180.0);

        ui.spacing_mut().item_spacing.y = gap;
        self.card_preview(ui, top_h);
        self.card_groups(ui, bottom_h);
    }

    fn card_preview(&mut self, ui: &mut Ui, height: f32) {
        card_sized(ui, height, Margin::same(14), |ui| {
            // Header row
            ui.horizontal(|ui| {
                ui.spacing_mut().item_spacing.x = 8.0;
                ui.label(RichText::new("数据预览").font(bold(14.5)).color(PAL.text));
                ui.label(
                    RichText::new(if self.mode_row {
                        "单击行设关键行 · 右键列头设固定列"
                    } else {
                        "单击列头设关键列 · 右键行设表头/表尾"
                    })
                    .font(body(12.0))
                    .color(PAL.muted),
                );
                ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                    ui.spacing_mut().item_spacing.x = 6.0;
                    if self.mode_row {
                        legend_pill(
                            ui,
                            "固定列",
                            PAL.col_fixed_text,
                            PAL.col_fixed_header,
                            PAL.col_fixed_text,
                        );
                        legend_pill(
                            ui,
                            "关键行",
                            PAL.row_key_edge,
                            PAL.row_key,
                            PAL.row_key_text,
                        );
                    } else {
                        legend_pill(ui, "关键列", PAL.accent, PAL.col_key, PAL.col_key_text);
                        legend_pill(
                            ui,
                            "表尾",
                            PAL.row_footer_edge,
                            PAL.row_footer,
                            PAL.row_footer_text,
                        );
                        legend_pill(
                            ui,
                            "表头",
                            PAL.row_header_edge,
                            PAL.row_header,
                            PAL.row_header_text,
                        );
                    }
                });
            });

            ui.add_space(8.0);
            self.preview_table_body(ui);
        });
    }

    fn preview_table_body(&mut self, ui: &mut Ui) {
        let Some(preview) = self.preview.clone() else {
            self.preview_empty_state(ui);
            return;
        };

        let avail = ui.available_size();
        Frame::new()
            .fill(PAL.surface)
            .stroke(Stroke::new(1.0_f32, PAL.border))
            .corner_radius(CornerRadius::same(8))
            .inner_margin(Margin::same(1))
            .show(ui, |ui| {
                ui.set_width((avail.x - 2.0).max(100.0));
                ui.set_height((avail.y - 2.0).max(80.0));
                ui.spacing_mut().item_spacing = vec2(0.0, 0.0);

                let row_no_w = 56.0_f32;
                let header_h = 31.0_f32;
                let row_h = 28.0_f32;
                let col_widths = self.preview_col_widths.clone();
                let cols_total: f32 = col_widths.iter().sum();
                let total_w = (row_no_w + cols_total).max(ui.available_width());

                // Sticky synchronized header strip
                let (header_bar_rect, _) =
                    ui.allocate_exact_size(vec2(ui.available_width(), header_h), Sense::hover());
                let scroll_x = self.preview_scroll_x;
                let enabled = ui.is_enabled();

                {
                    let painter = ui.painter().with_clip_rect(header_bar_rect);
                    painter.rect_filled(header_bar_rect, 0, PAL.table_header);

                    // "#" corner cell
                    let corner_rect = Rect::from_min_size(
                        pos2(header_bar_rect.left() - scroll_x, header_bar_rect.top()),
                        vec2(row_no_w, header_h),
                    );
                    if corner_rect.right() > header_bar_rect.left() {
                        painter.text(
                            corner_rect.center(),
                            Align2::CENTER_CENTER,
                            "#",
                            bold(12.5),
                            PAL.muted,
                        );
                        painter.vline(
                            corner_rect.right(),
                            header_bar_rect.y_range(),
                            Stroke::new(1.0_f32, PAL.separator),
                        );
                    }

                    // Column header cells
                    let mut x = corner_rect.right();
                    for (col_idx, header_text) in preview.column_headers.iter().enumerate() {
                        let cw = col_widths.get(col_idx).copied().unwrap_or(120.0);
                        let cell_rect =
                            Rect::from_min_size(pos2(x, header_bar_rect.top()), vec2(cw, header_h));
                        x += cw;

                        let vis = cell_rect.intersect(header_bar_rect);
                        if vis.width() <= 1.0 {
                            continue;
                        }

                        let is_key_col = !self.mode_row && preview.key_position == Some(col_idx);
                        let is_fixed_col = self.mode_row && header_text.ends_with("（固定）");

                        let sense = if enabled {
                            Sense::click()
                        } else {
                            Sense::hover()
                        };
                        let resp = ui.interact(vis, Id::new(("prev-col-hdr", col_idx)), sense);
                        let hovered = enabled && resp.hovered();

                        let bg = if is_key_col {
                            if hovered {
                                Color32::from_rgb(0xBF, 0xDB, 0xFE)
                            } else {
                                PAL.col_key_header
                            }
                        } else if is_fixed_col {
                            if hovered {
                                PAL.pressed
                            } else {
                                PAL.col_fixed_header
                            }
                        } else if hovered {
                            PAL.hover
                        } else {
                            PAL.table_header
                        };
                        painter.rect_filled(vis, 0, bg);

                        if is_key_col {
                            painter.hline(
                                vis.x_range(),
                                header_bar_rect.bottom() - 1.5,
                                Stroke::new(2.5_f32, PAL.accent),
                            );
                        }

                        let fg = if is_key_col {
                            PAL.col_key_text
                        } else if is_fixed_col {
                            PAL.col_fixed_text
                        } else {
                            PAL.text_2
                        };
                        let g = truncated_galley(
                            ui,
                            header_text,
                            bold(12.5),
                            fg,
                            (cw - 14.0).max(16.0),
                        );
                        painter.galley(
                            pos2(
                                cell_rect.left() + 8.0,
                                cell_rect.center().y - g.size().y / 2.0,
                            ),
                            g,
                            fg,
                        );
                        painter.vline(
                            cell_rect.right(),
                            header_bar_rect.y_range(),
                            Stroke::new(1.0_f32, PAL.separator),
                        );

                        if enabled {
                            if !self.mode_row {
                                resp.clone()
                                    .on_hover_cursor(CursorIcon::PointingHand)
                                    .on_hover_text(format!("{header_text}\n单击设为关键列"));
                                if resp.clicked() {
                                    if let Some(&col) = preview.preview_columns.get(col_idx) {
                                        self.key_column = col.to_string();
                                        self.queue_preview();
                                    }
                                }
                            } else {
                                resp.clone()
                                    .on_hover_text(format!("{header_text}\n右键可设为左右固定列"));
                            }

                            resp.context_menu(|ui| {
                                if let Some(&col) = preview.preview_columns.get(col_idx) {
                                    let letter = column_letter(col);
                                    if self.mode_row {
                                        let right = preview.max_column.saturating_sub(col) + 1;
                                        if ui
                                            .button(format!(
                                                "设为左侧固定列（前 {col} 列，至 {letter} 列）"
                                            ))
                                            .clicked()
                                        {
                                            self.header_cols = col.to_string();
                                            self.queue_preview();
                                            ui.close_menu();
                                        }
                                        if ui
                                            .button(format!(
                                                "设为右侧固定列（从 {letter} 列起，共 {right} 列）"
                                            ))
                                            .clicked()
                                        {
                                            self.footer_cols = right.to_string();
                                            self.queue_preview();
                                            ui.close_menu();
                                        }
                                        ui.separator();
                                        if ui.button("清除左侧固定列（设为 0）").clicked()
                                        {
                                            self.header_cols = "0".into();
                                            self.queue_preview();
                                            ui.close_menu();
                                        }
                                        if ui.button("清除右侧固定列（设为 0）").clicked()
                                        {
                                            self.footer_cols = "0".into();
                                            self.queue_preview();
                                            ui.close_menu();
                                        }
                                    } else if ui
                                        .button(format!("设为关键列（{letter} 列）"))
                                        .clicked()
                                    {
                                        self.key_column = col.to_string();
                                        self.queue_preview();
                                        ui.close_menu();
                                    }
                                }
                            });
                        }
                    }

                    painter.hline(
                        header_bar_rect.x_range(),
                        header_bar_rect.bottom(),
                        Stroke::new(1.0_f32, PAL.border_strong),
                    );
                }

                // Scrollable table body
                let body_h = ui.available_height().max(40.0);
                let out = egui::ScrollArea::both()
                    .id_salt("preview-body-scroll")
                    .auto_shrink([false, false])
                    .max_height(body_h)
                    .show(ui, |ui| {
                        ui.spacing_mut().item_spacing = vec2(0.0, 0.0);
                        let fixed_flags: Vec<bool> = preview
                            .column_headers
                            .iter()
                            .map(|h| self.mode_row && h.ends_with("（固定）"))
                            .collect();

                        // Map every (row_idx, col_idx) inside a visible merge to its index in preview.merges
                        let mut merge_of: HashMap<(usize, usize), usize> = HashMap::new();
                        for (m_idx, m) in preview.merges.iter().enumerate() {
                            for ri in m.row_start..=m.row_end {
                                for ci in m.col_start..=m.col_end {
                                    merge_of.insert((ri, ci), m_idx);
                                }
                            }
                        }

                        // Cumulative column offsets (relative to table left + row_no_w)
                        let mut col_offsets: Vec<f32> = Vec::with_capacity(col_widths.len() + 1);
                        let mut acc_x = 0.0_f32;
                        col_offsets.push(0.0);
                        for &cw in &col_widths {
                            acc_x += cw;
                            col_offsets.push(acc_x);
                        }

                        let mut row_rects: Vec<Rect> =
                            Vec::with_capacity(preview.preview_rows.len());
                        let mut hovered_cell: Option<(usize, usize)> = None;
                        let pointer_pos = ui.ctx().pointer_hover_pos();

                        for (row_idx, row) in preview.preview_rows.iter().enumerate() {
                            let (row_rect, row_resp) = ui.allocate_exact_size(
                                vec2(total_w, row_h),
                                if enabled && row.row_no.is_some() {
                                    Sense::click()
                                } else {
                                    Sense::hover()
                                },
                            );
                            row_rects.push(row_rect);

                            if ui.is_rect_visible(row_rect) {
                                let painter = ui.painter();
                                let row_hovered =
                                    enabled && row.row_no.is_some() && row_resp.hovered();

                                if row.kind == "gap" {
                                    painter.rect_filled(row_rect, 0, PAL.row_stripe);
                                    let gap_text = row
                                        .values
                                        .first()
                                        .map(|s| format!("⋯  {s}  ⋯"))
                                        .unwrap_or_else(|| "⋯".into());
                                    painter.text(
                                        pos2(
                                            row_rect.left() + row_no_w + 12.0,
                                            row_rect.center().y,
                                        ),
                                        Align2::LEFT_CENTER,
                                        gap_text,
                                        body(12.0),
                                        PAL.faint,
                                    );
                                    painter.hline(
                                        row_rect.x_range(),
                                        row_rect.bottom(),
                                        Stroke::new(1.0_f32, PAL.separator),
                                    );
                                    continue;
                                }

                                let base_bg = match row.kind {
                                    "header" => PAL.row_header,
                                    "footer" => PAL.row_footer,
                                    "keyrow" => PAL.row_key,
                                    _ if row_idx % 2 == 1 => PAL.row_stripe,
                                    _ => PAL.surface,
                                };
                                let row_bg = if row_hovered && row.kind == "data" {
                                    PAL.hover
                                } else {
                                    base_bg
                                };
                                painter.rect_filled(row_rect, 0, row_bg);

                                // Row number cell
                                let num_rect =
                                    Rect::from_min_size(row_rect.min, vec2(row_no_w, row_h));
                                let edge_color = match row.kind {
                                    "header" => Some(PAL.row_header_edge),
                                    "footer" => Some(PAL.row_footer_edge),
                                    "keyrow" => Some(PAL.row_key_edge),
                                    _ => None,
                                };
                                if let Some(ec) = edge_color {
                                    let bar = Rect::from_min_size(row_rect.min, vec2(3.0, row_h));
                                    painter.rect_filled(bar, 0, ec);
                                }
                                let (num_label, num_fg, num_font) = match (row.kind, row.row_no) {
                                    ("keyrow", Some(n)) => {
                                        (format!("★ {n}"), PAL.row_key_text, bold(12.0))
                                    }
                                    ("header", Some(n)) => {
                                        (n.to_string(), PAL.row_header_text, bold(12.0))
                                    }
                                    ("footer", Some(n)) => {
                                        (n.to_string(), PAL.row_footer_text, bold(12.0))
                                    }
                                    (_, Some(n)) => (n.to_string(), PAL.muted, body(12.0)),
                                    _ => ("⋯".into(), PAL.faint, body(12.0)),
                                };
                                painter.text(
                                    num_rect.center(),
                                    Align2::CENTER_CENTER,
                                    num_label,
                                    num_font,
                                    num_fg,
                                );
                                painter.vline(
                                    num_rect.right(),
                                    row_rect.y_range(),
                                    Stroke::new(1.0_f32, PAL.separator),
                                );

                                // Non-merged data cells
                                let mut cx = num_rect.right();
                                for (col_idx, value) in row.values.iter().enumerate() {
                                    let cw = col_widths.get(col_idx).copied().unwrap_or(120.0);
                                    let cell_rect = Rect::from_min_size(
                                        pos2(cx, row_rect.top()),
                                        vec2(cw, row_h),
                                    );
                                    cx += cw;

                                    if merge_of.contains_key(&(row_idx, col_idx)) {
                                        continue;
                                    }

                                    let is_key_col =
                                        !self.mode_row && preview.key_position == Some(col_idx);
                                    let is_fixed_col =
                                        fixed_flags.get(col_idx).copied().unwrap_or(false);

                                    if is_key_col && row.kind == "data" {
                                        let tint = if row_idx % 2 == 1 {
                                            PAL.col_key
                                        } else {
                                            PAL.accent_soft
                                        };
                                        painter.rect_filled(cell_rect, 0, tint);
                                    } else if is_fixed_col && row.kind == "data" {
                                        painter.rect_filled(cell_rect, 0, PAL.col_fixed);
                                    }

                                    let fg = if is_key_col && row.kind == "data" {
                                        PAL.col_key_text
                                    } else if row.kind == "keyrow" {
                                        PAL.row_key_text
                                    } else {
                                        PAL.text
                                    };
                                    let cell_font = if row.kind == "header" || row.kind == "keyrow"
                                    {
                                        bold(12.5)
                                    } else {
                                        body(12.5)
                                    };
                                    if !value.is_empty() {
                                        let max_text_w = (cw - 14.0).max(12.0);
                                        let g =
                                            truncated_galley(ui, value, cell_font, fg, max_text_w);
                                        painter.galley(
                                            pos2(
                                                cell_rect.left() + 8.0,
                                                cell_rect.center().y - g.size().y / 2.0,
                                            ),
                                            g,
                                            fg,
                                        );
                                    }
                                    painter.vline(
                                        cell_rect.right(),
                                        row_rect.y_range(),
                                        Stroke::new(1.0_f32, PAL.separator),
                                    );
                                }

                                painter.hline(
                                    row_rect.x_range(),
                                    row_rect.bottom(),
                                    Stroke::new(1.0_f32, PAL.separator),
                                );
                            }

                            // Row interactions (left-click in row mode, right-click context menu, truncated cell tooltip)
                            if enabled {
                                if row_resp.hovered() {
                                    if let Some(pos) = pointer_pos {
                                        let mut hx = row_rect.left() + row_no_w;
                                        for col_idx in 0..row.values.len() {
                                            let cw =
                                                col_widths.get(col_idx).copied().unwrap_or(120.0);
                                            if pos.x >= hx && pos.x < hx + cw {
                                                hovered_cell = Some((row_idx, col_idx));
                                                break;
                                            }
                                            hx += cw;
                                        }
                                    }
                                }
                                if let Some(number) = row.row_no {
                                    if self.mode_row {
                                        if row_resp.clicked() {
                                            self.key_row = number.to_string();
                                            self.queue_preview();
                                        }
                                        row_resp.clone().on_hover_cursor(CursorIcon::PointingHand);
                                    }
                                    row_resp.context_menu(|ui| {
                                        if !self.mode_row {
                                            let bottom = preview.max_row.saturating_sub(number) + 1;
                                            if ui
                                                .button(format!(
                                                    "设为表头截止行（表头 = {number} 行）"
                                                ))
                                                .clicked()
                                            {
                                                self.header_rows = number.to_string();
                                                self.auto_header_note = None;
                                                self.queue_preview();
                                                ui.close_menu();
                                            }
                                            if ui
                                                .button(format!(
                                                    "设为表尾起始行（表尾 = {bottom} 行）"
                                                ))
                                                .clicked()
                                            {
                                                self.footer_rows = bottom.to_string();
                                                self.queue_preview();
                                                ui.close_menu();
                                            }
                                            ui.separator();
                                            if ui.button("清除表头（设为 0 行）").clicked()
                                            {
                                                self.header_rows = "0".into();
                                                self.auto_header_note = None;
                                                self.queue_preview();
                                                ui.close_menu();
                                            }
                                            if ui.button("清除表尾（设为 0 行）").clicked()
                                            {
                                                self.footer_rows = "0".into();
                                                self.queue_preview();
                                                ui.close_menu();
                                            }
                                        } else if ui
                                            .button(format!("设为关键行（第 {number} 行）"))
                                            .clicked()
                                        {
                                            self.key_row = number.to_string();
                                            self.queue_preview();
                                            ui.close_menu();
                                        }
                                    });
                                }
                            }
                        }

                        // Paint true merged cells cleanly on top (single unified cell, no duplicate text or internal gridlines)
                        if let Some(first_rect) = row_rects.first() {
                            let base_x = first_rect.left() + row_no_w;
                            let painter = ui.painter();
                            for m in &preview.merges {
                                let (Some(&top_rect), Some(&bot_rect)) =
                                    (row_rects.get(m.row_start), row_rects.get(m.row_end))
                                else {
                                    continue;
                                };
                                let (Some(&x0), Some(&x1)) =
                                    (col_offsets.get(m.col_start), col_offsets.get(m.col_end + 1))
                                else {
                                    continue;
                                };
                                let merge_rect = Rect::from_min_max(
                                    pos2(base_x + x0, top_rect.top()),
                                    pos2(base_x + x1, bot_rect.bottom()),
                                );
                                if !ui.is_rect_visible(merge_rect) {
                                    continue;
                                }
                                let kind = preview
                                    .preview_rows
                                    .get(m.row_start)
                                    .map(|r| r.kind)
                                    .unwrap_or("data");
                                let is_single_key_col = !self.mode_row
                                    && m.col_start == m.col_end
                                    && preview.key_position == Some(m.col_start);
                                let is_single_fixed_col = self.mode_row
                                    && m.col_start == m.col_end
                                    && fixed_flags.get(m.col_start).copied().unwrap_or(false);

                                let fill = match kind {
                                    "header" => PAL.row_header,
                                    "footer" => PAL.row_footer,
                                    "keyrow" => PAL.row_key,
                                    _ if is_single_key_col => PAL.accent_soft,
                                    _ if is_single_fixed_col => PAL.col_fixed,
                                    _ => PAL.surface,
                                };
                                painter.rect_filled(merge_rect, 0, fill);
                                painter.rect_stroke(
                                    merge_rect,
                                    0,
                                    Stroke::new(1.0_f32, PAL.separator),
                                    StrokeKind::Inside,
                                );

                                if !m.text.is_empty() {
                                    let fg = if is_single_key_col && kind == "data" {
                                        PAL.col_key_text
                                    } else if kind == "keyrow" {
                                        PAL.row_key_text
                                    } else {
                                        PAL.text
                                    };
                                    let is_title_banner = kind == "header"
                                        && m.row_start == 0
                                        && m.col_end >= m.col_start + 2;
                                    let cell_font = if is_title_banner {
                                        bold(13.5)
                                    } else if kind == "header" || kind == "keyrow" {
                                        bold(12.5)
                                    } else {
                                        body(12.5)
                                    };
                                    let max_w = (merge_rect.width() - 16.0).max(12.0);
                                    let g = truncated_galley(ui, &m.text, cell_font, fg, max_w);
                                    let center_h = m.col_end > m.col_start || kind == "header";
                                    let text_x = if center_h {
                                        (merge_rect.center().x - g.size().x / 2.0)
                                            .max(merge_rect.left() + 8.0)
                                    } else {
                                        merge_rect.left() + 8.0
                                    };
                                    let text_y = merge_rect.center().y - g.size().y / 2.0;
                                    painter.galley(pos2(text_x, text_y), g, fg);
                                }
                            }
                        }

                        // Hover tooltip for truncated cells (both regular and merged)
                        if let Some((ri, ci)) = hovered_cell {
                            let tooltip = if let Some(&m_idx) = merge_of.get(&(ri, ci)) {
                                let m = &preview.merges[m_idx];
                                let span_w = col_offsets
                                    .get(m.col_end + 1)
                                    .zip(col_offsets.get(m.col_start))
                                    .map(|(x1, x0)| x1 - x0)
                                    .unwrap_or(120.0);
                                (!m.text.is_empty() && estimate_text_px(&m.text) > span_w - 16.0)
                                    .then_some(m.text.as_str())
                            } else {
                                let cw = col_widths.get(ci).copied().unwrap_or(120.0);
                                preview
                                    .preview_rows
                                    .get(ri)
                                    .and_then(|r| r.values.get(ci))
                                    .filter(|v| !v.is_empty() && estimate_text_px(v) > cw - 14.0)
                                    .map(String::as_str)
                            };
                            if let Some(full_text) = tooltip {
                                egui::show_tooltip_at_pointer(
                                    ui.ctx(),
                                    ui.layer_id(),
                                    Id::new("preview-cell-tooltip"),
                                    |ui| {
                                        ui.label(
                                            RichText::new(full_text)
                                                .font(body(12.5))
                                                .color(PAL.text),
                                        );
                                    },
                                );
                            }
                        }
                    });

                let new_x = out.state.offset.x;
                if (new_x - self.preview_scroll_x).abs() > 0.5 {
                    self.preview_scroll_x = new_x;
                    ui.ctx().request_repaint();
                }
            });
    }

    fn preview_empty_state(&mut self, ui: &mut Ui) {
        let avail = ui.available_size();
        Frame::new()
            .fill(PAL.input)
            .stroke(Stroke::new(1.0_f32, PAL.border))
            .corner_radius(CornerRadius::same(8))
            .show(ui, |ui| {
                ui.set_width((avail.x - 2.0).max(100.0));
                ui.set_height((avail.y - 2.0).max(80.0));

                ui.vertical_centered(|ui| {
                    let v_pad = ((avail.y - 196.0) * 0.45).max(14.0);
                    ui.add_space(v_pad);

                    if self.busy {
                        ui.add(egui::Spinner::new().size(28.0).color(PAL.accent));
                        ui.add_space(10.0);
                        ui.label(
                            RichText::new("正在读取工作表并生成预览……")
                                .font(bold(14.5))
                                .color(PAL.text),
                        );
                        return;
                    }

                    // Emblem inside soft blue circle
                    let (emblem_rect, _) = ui.allocate_exact_size(vec2(64.0, 64.0), Sense::hover());
                    ui.painter()
                        .circle_filled(emblem_rect.center(), 32.0, PAL.accent_soft);
                    paint_spreadsheet_logo(
                        ui.painter(),
                        Rect::from_center_size(emblem_rect.center(), vec2(36.0, 36.0)),
                    );

                    ui.add_space(10.0);
                    ui.label(
                        RichText::new("选择 Excel 文件开始拆分")
                            .font(bold(16.0))
                            .color(PAL.text),
                    );
                    ui.add_space(4.0);
                    ui.label(
                        RichText::new(format!(
                            "点击下方按钮选择文件，或直接将文件拖拽到此窗口（{SHORTCUT_OPEN}）"
                        ))
                        .font(body(12.5))
                        .color(PAL.muted),
                    );
                    ui.add_space(10.0);

                    // Supported format chips
                    ui.horizontal(|ui| {
                        let chips_w = 54.0 * 4.0 + 6.0 * 3.0;
                        let lead = ((ui.available_width() - chips_w) * 0.5).max(0.0);
                        ui.add_space(lead);
                        ui.spacing_mut().item_spacing.x = 6.0;
                        for ext in [".xlsx", ".xlsm", ".xls", ".et"] {
                            badge_pill(ui, ext, PAL.text_2, PAL.subtle);
                        }
                    });

                    ui.add_space(14.0);
                    if primary_cta_button(ui, "选择 Excel 文件", !self.splitting).clicked() {
                        self.choose_input();
                    }
                });
            });
    }

    fn card_groups(&mut self, ui: &mut Ui, height: f32) {
        card_sized(ui, height, Margin::same(14), |ui| {
            let preview_opt = self.preview.clone();
            let unit = if self.mode_row { "列" } else { "行" };

            // Header bar: Title + summary pill + filter + selection actions
            ui.horizontal(|ui| {
                ui.spacing_mut().item_spacing.x = 8.0;
                ui.label(
                    RichText::new("拆分对象与输出预览")
                        .font(bold(14.5))
                        .color(PAL.text),
                );

                if let Some(preview) = &preview_opt {
                    let selected_count = preview
                        .split_objects
                        .iter()
                        .filter(|(name, _)| !self.excluded.contains(name))
                        .count();
                    let selected_rows: usize = preview
                        .split_objects
                        .iter()
                        .filter(|(name, _)| !self.excluded.contains(name))
                        .map(|(_, c)| *c)
                        .sum();
                    let summary = format!(
                        "共 {} 组 · 已选 {} 组 · {} {unit}",
                        format_num(preview.split_objects.len() as u64),
                        format_num(selected_count as u64),
                        format_num(selected_rows as u64),
                    );
                    let (fg, bg) = if selected_count > 0 {
                        (PAL.accent, PAL.accent_soft)
                    } else {
                        (PAL.warning, PAL.warning_soft)
                    };
                    badge_pill(ui, &summary, fg, bg);
                }

                ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                    ui.spacing_mut().item_spacing.x = 4.0;
                    let has_groups = preview_opt
                        .as_ref()
                        .is_some_and(|p| !p.split_objects.is_empty());

                    if quiet_button(ui, "反选", has_groups).clicked() {
                        if let Some(preview) = &preview_opt {
                            let targets = self.matching_group_names(preview);
                            for name in targets {
                                if self.excluded.contains(&name) {
                                    self.excluded.remove(&name);
                                } else {
                                    self.excluded.insert(name);
                                }
                            }
                            self.plan_dirty = true;
                        }
                    }
                    if quiet_button(ui, "全不选", has_groups).clicked() {
                        if let Some(preview) = &preview_opt {
                            for name in self.matching_group_names(preview) {
                                self.excluded.insert(name);
                            }
                            self.plan_dirty = true;
                        }
                    }
                    if quiet_button(ui, "全选", has_groups).clicked() {
                        if let Some(preview) = &preview_opt {
                            for name in self.matching_group_names(preview) {
                                self.excluded.remove(&name);
                            }
                            self.plan_dirty = true;
                        }
                    }

                    if !self.group_filter.is_empty() && quiet_button(ui, "×", true).clicked() {
                        self.group_filter.clear();
                    }
                    ui.add_sized(
                        vec2(148.0, 26.0),
                        egui::TextEdit::singleline(&mut self.group_filter)
                            .hint_text("筛选分组…")
                            .font(body(12.5)),
                    );
                });
            });

            ui.add_space(8.0);
            self.groups_table_body(ui, preview_opt.as_deref());
        });
    }

    fn matching_group_names(&self, preview: &Preview) -> Vec<String> {
        let needle = self.group_filter.trim().to_lowercase();
        preview
            .split_objects
            .iter()
            .filter(|(name, _)| {
                if needle.is_empty() {
                    return true;
                }
                name.to_lowercase().contains(&needle)
                    || self
                        .planned_map
                        .get(name)
                        .is_some_and(|out| out.to_lowercase().contains(&needle))
            })
            .map(|(name, _)| name.clone())
            .collect()
    }

    fn groups_table_body(&mut self, ui: &mut Ui, preview_opt: Option<&Preview>) {
        let avail = ui.available_size();
        let Some(preview) = preview_opt else {
            Frame::new()
                .fill(PAL.input)
                .stroke(Stroke::new(1.0_f32, PAL.border))
                .corner_radius(CornerRadius::same(8))
                .show(ui, |ui| {
                    ui.set_width((avail.x - 2.0).max(100.0));
                    ui.set_height((avail.y - 2.0).max(60.0));
                    ui.vertical_centered(|ui| {
                        ui.add_space(((avail.y - 24.0) * 0.45).max(12.0));
                        ui.label(
                            RichText::new("生成预览后，可在此勾选需要输出的分组并查看预计文件名")
                                .font(body(13.0))
                                .color(PAL.muted),
                        );
                    });
                });
            return;
        };

        let unit = if self.mode_row { "列" } else { "行" };
        let needle = self.group_filter.trim().to_lowercase();
        let visible_rows: Vec<(String, usize)> = preview
            .split_objects
            .iter()
            .filter(|(name, _)| {
                if needle.is_empty() {
                    return true;
                }
                name.to_lowercase().contains(&needle)
                    || self
                        .planned_map
                        .get(name)
                        .is_some_and(|out| out.to_lowercase().contains(&needle))
            })
            .cloned()
            .collect();

        let blank_name = preview.blank_group.as_deref();
        let enabled = ui.is_enabled();

        Frame::new()
            .fill(PAL.surface)
            .stroke(Stroke::new(1.0_f32, PAL.border))
            .corner_radius(CornerRadius::same(8))
            .inner_margin(Margin::same(1))
            .show(ui, |ui| {
                let inner_w = (avail.x - 2.0).max(160.0);
                let inner_h = (avail.y - 2.0).max(60.0);
                ui.set_width(inner_w);
                ui.set_height(inner_h);
                ui.spacing_mut().item_spacing = vec2(0.0, 0.0);

                let check_w = 40.0_f32;
                let count_w = 84.0_f32;
                let name_w = ((inner_w - check_w - count_w) * 0.38).clamp(130.0, 280.0);
                let out_w = (inner_w - check_w - name_w - count_w).max(100.0);

                // Table header
                let header_h = 28.0;
                let (h_rect, _) = ui.allocate_exact_size(vec2(inner_w, header_h), Sense::hover());
                {
                    let p = ui.painter();
                    p.rect_filled(h_rect, 0, PAL.table_header);

                    let visible_selected = visible_rows
                        .iter()
                        .filter(|(n, _)| !self.excluded.contains(n))
                        .count();
                    let all_on = !visible_rows.is_empty() && visible_selected == visible_rows.len();
                    let some_on = visible_selected > 0 && !all_on;

                    let master_rect = Rect::from_min_size(h_rect.min, vec2(check_w, header_h));
                    let master_resp = ui.interact(
                        master_rect,
                        Id::new("groups-master-check"),
                        if enabled && !visible_rows.is_empty() {
                            Sense::click()
                        } else {
                            Sense::hover()
                        },
                    );
                    paint_checkbox(
                        p,
                        master_rect.center(),
                        all_on,
                        some_on,
                        enabled && master_resp.hovered(),
                        enabled && !visible_rows.is_empty(),
                    );
                    if enabled && master_resp.clicked() && !visible_rows.is_empty() {
                        if all_on {
                            for (n, _) in &visible_rows {
                                self.excluded.insert(n.clone());
                            }
                        } else {
                            for (n, _) in &visible_rows {
                                self.excluded.remove(n);
                            }
                        }
                        self.plan_dirty = true;
                    }
                    if enabled && !visible_rows.is_empty() {
                        master_resp.on_hover_cursor(CursorIcon::PointingHand);
                    }

                    let out_title = if self.single {
                        "预计工作表名称"
                    } else {
                        "预计输出文件"
                    };
                    p.text(
                        pos2(h_rect.left() + check_w + 8.0, h_rect.center().y),
                        Align2::LEFT_CENTER,
                        "拆分对象",
                        bold(12.0),
                        PAL.muted,
                    );
                    p.text(
                        pos2(
                            h_rect.left() + check_w + name_w + count_w * 0.5,
                            h_rect.center().y,
                        ),
                        Align2::CENTER_CENTER,
                        "数据量",
                        bold(12.0),
                        PAL.muted,
                    );
                    p.text(
                        pos2(
                            h_rect.left() + check_w + name_w + count_w + 8.0,
                            h_rect.center().y,
                        ),
                        Align2::LEFT_CENTER,
                        out_title,
                        bold(12.0),
                        PAL.muted,
                    );
                    p.hline(
                        h_rect.x_range(),
                        h_rect.bottom(),
                        Stroke::new(1.0_f32, PAL.border),
                    );
                }

                // Body rows (virtualized via show_rows for effortless large-table speed)
                let body_h = (inner_h - header_h).max(30.0);
                if visible_rows.is_empty() {
                    ui.vertical_centered(|ui| {
                        ui.add_space((body_h * 0.38).max(10.0));
                        let msg = if preview.split_objects.is_empty() {
                            "当前设置下没有可拆分的数据分组".to_string()
                        } else {
                            format!("没有匹配“{}”的分组", self.group_filter.trim())
                        };
                        ui.label(RichText::new(msg).font(body(13.0)).color(PAL.muted));
                    });
                    return;
                }

                let row_h = 30.0_f32;
                egui::ScrollArea::vertical()
                    .id_salt("groups-list-scroll")
                    .auto_shrink([false, false])
                    .max_height(body_h)
                    .show_rows(ui, row_h, visible_rows.len(), |ui, range| {
                        ui.spacing_mut().item_spacing = vec2(0.0, 0.0);
                        for idx in range {
                            let (name, count) = &visible_rows[idx];
                            let checked = !self.excluded.contains(name);
                            let is_blank = blank_name == Some(name.as_str());

                            let (row_rect, resp) = ui.allocate_exact_size(
                                vec2(inner_w, row_h),
                                if enabled {
                                    Sense::click()
                                } else {
                                    Sense::hover()
                                },
                            );

                            if enabled && resp.clicked() {
                                if checked {
                                    self.excluded.insert(name.clone());
                                } else {
                                    self.excluded.remove(name);
                                }
                                self.plan_dirty = true;
                            }

                            let hovered = enabled && resp.hovered();
                            let p = ui.painter();
                            let bg = if hovered {
                                PAL.hover
                            } else if idx % 2 == 1 {
                                PAL.row_stripe
                            } else {
                                PAL.surface
                            };
                            p.rect_filled(row_rect, 0, bg);

                            // Checkbox
                            paint_checkbox(
                                p,
                                pos2(row_rect.left() + check_w * 0.5, row_rect.center().y),
                                checked,
                                false,
                                hovered,
                                enabled,
                            );

                            // Group name
                            let name_color = if !checked {
                                PAL.faint
                            } else if is_blank {
                                PAL.warning
                            } else {
                                PAL.text
                            };
                            let name_g = truncated_galley(
                                ui,
                                name,
                                body(13.0),
                                name_color,
                                (name_w - 16.0).max(30.0),
                            );
                            p.galley(
                                pos2(
                                    row_rect.left() + check_w + 8.0,
                                    row_rect.center().y - name_g.size().y / 2.0,
                                ),
                                name_g,
                                name_color,
                            );

                            // Count badge pill
                            let count_label = format!("{} {unit}", format_num(*count as u64));
                            let (badge_fg, badge_bg) = if checked {
                                (PAL.text_2, PAL.subtle)
                            } else {
                                (PAL.faint, PAL.input)
                            };
                            let cg =
                                ui.fonts(|f| f.layout_no_wrap(count_label, body(11.5), badge_fg));
                            let pill_w = (cg.size().x + 12.0).min(count_w - 8.0);
                            let pill_rect = Rect::from_center_size(
                                pos2(
                                    row_rect.left() + check_w + name_w + count_w * 0.5,
                                    row_rect.center().y,
                                ),
                                vec2(pill_w, 20.0),
                            );
                            p.rect_filled(pill_rect, 10, badge_bg);
                            p.galley(
                                pos2(
                                    pill_rect.center().x - cg.size().x / 2.0,
                                    pill_rect.center().y - cg.size().y / 2.0,
                                ),
                                cg,
                                badge_fg,
                            );

                            // Planned output file / sheet title
                            let (out_text, out_color) = if !checked {
                                ("不输出".to_string(), PAL.faint)
                            } else if self.naming_error.is_some() && !self.single {
                                ("命名规则无效".to_string(), PAL.danger)
                            } else {
                                (
                                    self.planned_map.get(name).cloned().unwrap_or_default(),
                                    PAL.text_2,
                                )
                            };
                            let out_g = truncated_galley(
                                ui,
                                &out_text,
                                body(12.5),
                                out_color,
                                (out_w - 16.0).max(40.0),
                            );
                            p.galley(
                                pos2(
                                    row_rect.left() + check_w + name_w + count_w + 8.0,
                                    row_rect.center().y - out_g.size().y / 2.0,
                                ),
                                out_g,
                                out_color,
                            );

                            p.hline(
                                row_rect.x_range(),
                                row_rect.bottom(),
                                Stroke::new(1.0_f32, PAL.separator),
                            );

                            if enabled {
                                let resp = resp.on_hover_cursor(CursorIcon::PointingHand);
                                if checked && !out_text.is_empty() {
                                    resp.on_hover_text(format!("{name}  →  {out_text}"));
                                }
                            }
                        }
                    });
            });
    }

    fn status_bar(&mut self, ui: &mut Ui, start: &mut bool) {
        let full_h = ui.available_height();
        ui.allocate_ui_with_layout(
            vec2(ui.available_width(), full_h),
            Layout::left_to_right(Align::Center),
            |ui| {
                ui.spacing_mut().item_spacing.x = 8.0;

                // Status dot
                let dot_color = match self.status_tone {
                    StatusTone::Idle => PAL.faint,
                    StatusTone::Busy => PAL.accent,
                    StatusTone::Success => PAL.success,
                    StatusTone::Warning => PAL.warning,
                    StatusTone::Error => PAL.danger,
                };
                let (dot_rect, _) = ui.allocate_exact_size(vec2(10.0, 10.0), Sense::hover());
                ui.painter()
                    .circle_filled(dot_rect.center(), 4.2, dot_color);

                // Reserve space on the right so status text truncates cleanly without pushing buttons
                let right_reserve = if self.splitting { 360.0 } else { 320.0 };
                let text_w = (ui.available_width() - right_reserve).max(160.0);
                let status_resp = ui.add_sized(
                    vec2(text_w, 24.0),
                    egui::Label::new(
                        RichText::new(&self.status)
                            .font(body(13.0))
                            .color(PAL.text_2),
                    )
                    .wrap_mode(TextWrapMode::Truncate)
                    .selectable(false),
                );
                status_resp.on_hover_text(&self.status);

                ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                    ui.spacing_mut().item_spacing.x = 10.0;
                    if self.splitting {
                        if danger_soft_button(ui, "取消拆分", true).clicked() {
                            self.cancel_split();
                        }
                        let (fraction, step_text) = self
                            .progress
                            .lock()
                            .ok()
                            .and_then(|slot| slot.clone())
                            .map(|(done, total, _)| {
                                (
                                    done as f32 / total.max(1) as f32,
                                    format!("{}/{}", done.min(total), total),
                                )
                            })
                            .unwrap_or((0.0, "准备中…".into()));
                        ui.label(RichText::new(step_text).font(bold(12.5)).color(PAL.accent));
                        progress_bar(ui, fraction, 170.0);
                    } else {
                        let ready = self.is_ready();
                        if primary_cta_button(ui, "开始拆分", ready)
                            .on_hover_text(format!("开始执行拆分（{SHORTCUT_START}）"))
                            .clicked()
                        {
                            *start = true;
                        }
                        if !self.plan_text.is_empty() {
                            ui.label(
                                RichText::new(&self.plan_text)
                                    .font(body(12.5))
                                    .color(PAL.muted),
                            );
                        }
                    }
                });
            },
        );
    }

    fn dialogs(&mut self, ctx: &egui::Context) {
        if self.help {
            let clicked_bg = modal_dialog(
                ctx,
                "help-modal",
                "使用说明",
                ModalTone::Info,
                520.0,
                |ui| {
                    ui.spacing_mut().item_spacing.y = 8.0;

                    ui.label(RichText::new("操作步骤").font(bold(13.5)).color(PAL.text));
                    for step in [
                        "1. 点击“选择文件”或直接将 Excel 拖入窗口，选择需要拆分的工作表。",
                        "2. 选择拆分方式（按列拆行 / 按行拆列），设置表头表尾或左右固定列与关键列/行。",
                        "   • 在预览表中，单击列头（或行）可直接设为关键列（或关键行）。",
                        "   • 右键单击行或列头可快速设置表头/表尾或左右固定列分界。",
                        "3. 在“拆分对象”中勾选要输出的分组，设置输出目录、输出方式与文件命名规则。",
                        "4. 点击“开始拆分”。拆分期间可随时取消，未完成不会留下半成品文件。",
                    ] {
                        ui.label(RichText::new(step).font(body(12.5)).color(PAL.text_2));
                    }

                    ui.add_space(4.0);
                    ui.label(
                        RichText::new("文件命名占位符")
                            .font(bold(13.5))
                            .color(PAL.text),
                    );
                    ui.horizontal_wrapped(|ui| {
                        ui.spacing_mut().item_spacing = vec2(8.0, 6.0);
                        for &(token, desc) in PLACEHOLDERS {
                            badge_pill(ui, &format!("{token} {desc}"), PAL.accent, PAL.accent_soft);
                        }
                    });

                    ui.add_space(4.0);
                    ui.label(RichText::new("快捷键").font(bold(13.5)).color(PAL.text));
                    ui.horizontal_wrapped(|ui| {
                        ui.spacing_mut().item_spacing = vec2(8.0, 6.0);
                        for (k, desc) in [
                            (SHORTCUT_OPEN, "打开文件"),
                            ("F5", "重新读取"),
                            (SHORTCUT_START, "开始拆分"),
                            ("Esc", "关闭弹窗 / 取消拆分"),
                        ] {
                            badge_pill(ui, &format!("{k}  {desc}"), PAL.text_2, PAL.subtle);
                        }
                    });

                    ui.add_space(4.0);
                    ui.label(
                        RichText::new(
                            "注：预览只显示部分行列，拆分时处理整张工作表。公式由 Excel/WPS 打开输出文件时重算。.xls 与旧版 .et 需要本机安装 Excel/WPS 或 LibreOffice。",
                        )
                        .font(body(12.0))
                        .color(PAL.muted),
                    );
                },
                |ui| {
                    if primary_button(ui, "知道了", true).clicked() {
                        self.help = false;
                    }
                },
            );
            if clicked_bg {
                self.help = false;
            }
        }

        if let Some((title, message, tone)) = self.dialog.clone() {
            let ask_open = self.ask_open.clone();
            let mut close = false;
            let clicked_bg = modal_dialog(
                ctx,
                "result-modal",
                &title,
                tone,
                440.0,
                |ui| {
                    egui::ScrollArea::vertical()
                        .max_height(260.0)
                        .show(ui, |ui| {
                            ui.label(RichText::new(&message).font(body(13.0)).color(PAL.text_2));
                        });
                },
                |ui| {
                    ui.spacing_mut().item_spacing.x = 8.0;
                    if let Some(path) = &ask_open {
                        if primary_button(ui, "打开输出目录", true).clicked() {
                            Self::open_dir(path);
                            close = true;
                        }
                        if outline_button(ui, "关闭", true).clicked() {
                            close = true;
                        }
                    } else if primary_button(ui, "确定", true).clicked() {
                        close = true;
                    }
                },
            );
            if close || clicked_bg {
                self.dialog = None;
                self.ask_open = None;
            }
        }
    }
}

fn is_supported_excel(path: &Path) -> bool {
    path.extension()
        .and_then(|e| e.to_str())
        .is_some_and(|ext| {
            let lower = ext.to_ascii_lowercase();
            SUPPORTED_EXTS.contains(&lower.as_str())
        })
}

fn format_num(n: u64) -> String {
    let s = n.to_string();
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len() + s.len() / 3);
    for (i, &b) in bytes.iter().enumerate() {
        if i > 0 && (bytes.len() - i).is_multiple_of(3) {
            out.push(',');
        }
        out.push(b as char);
    }
    out
}

fn estimate_text_px(text: &str) -> f32 {
    let mut w = 0.0_f32;
    for ch in text.chars() {
        w += if ch.is_ascii() { 7.5 } else { 13.5 };
    }
    w
}

fn estimate_col_widths(preview: &Preview) -> Vec<f32> {
    let mut widths: Vec<f32> = preview
        .column_headers
        .iter()
        .map(|h| (estimate_text_px(h) + 22.0).clamp(92.0, 190.0))
        .collect();
    // Skip horizontally merged cells when measuring single columns so wide banner titles don't bloat col A.
    let mut hmerged_anchors: HashSet<(usize, usize)> = HashSet::new();
    for m in &preview.merges {
        if m.col_end > m.col_start {
            for ri in m.row_start..=m.row_end {
                for ci in m.col_start..=m.col_end {
                    hmerged_anchors.insert((ri, ci));
                }
            }
        }
    }
    for (ri, row) in preview.preview_rows.iter().enumerate() {
        if row.kind == "gap" {
            continue;
        }
        for (ci, val) in row.values.iter().enumerate() {
            if hmerged_anchors.contains(&(ri, ci)) {
                continue;
            }
            if let Some(w) = widths.get_mut(ci) {
                let est = (estimate_text_px(val) + 20.0).clamp(92.0, 190.0);
                if est > *w {
                    *w = est;
                }
            }
        }
    }
    for m in &preview.merges {
        if m.col_end > m.col_start && !m.text.is_empty() {
            let span = (m.col_end - m.col_start + 1) as f32;
            let needed = (estimate_text_px(&m.text) + 24.0).min(span * 190.0);
            let current: f32 = (m.col_start..=m.col_end)
                .filter_map(|ci| widths.get(ci))
                .sum();
            if needed > current {
                let extra = (needed - current) / span;
                for ci in m.col_start..=m.col_end {
                    if let Some(w) = widths.get_mut(ci) {
                        *w = (*w + extra).min(190.0);
                    }
                }
            }
        }
    }
    widths
}

fn worker(jobs: Receiver<Job>, results: Sender<Outcome>, progress: ProgressSlot) {
    let mut source: Option<Source> = None;
    while let Ok(job) = jobs.recv() {
        let generation = match &job {
            Job::Load { generation, .. }
            | Job::DetectHeader { generation, .. }
            | Job::Preview { generation, .. }
            | Job::Split { generation, .. } => *generation,
        };
        let outcome =
            run_job(job, &mut source, &progress).unwrap_or_else(|message| Outcome::Failed {
                generation,
                message,
            });
        if results.send(outcome).is_err() {
            break;
        }
    }
}

fn run_job(
    job: Job,
    source: &mut Option<Source>,
    progress: &ProgressSlot,
) -> Result<Outcome, String> {
    match job {
        Job::Load { path, generation } => {
            *source = None;
            let loaded = Source::load(generation, path)?;
            let first = loaded.book.sheet(None).map_err(|err| err.to_string())?;
            let outcome = Outcome::Loaded {
                generation,
                sheets: loaded.book.sheet_names(),
                rows: first.max_row,
                cols: first.max_col,
                detected_header_rows: detect_header_rows(&loaded.book, first),
            };
            *source = Some(loaded);
            Ok(outcome)
        }
        Job::DetectHeader {
            generation,
            source_id,
            sheet,
        } => {
            let Some(source) = source.as_ref().filter(|src| src.id == source_id) else {
                return Ok(Outcome::SourceChanged { generation });
            };
            let book = &source.book;
            let found = book.sheet(Some(&sheet)).map_err(|err| err.to_string())?;
            Ok(Outcome::DetectedHeader {
                generation,
                rows: found.max_row,
                cols: found.max_col,
                header_rows: detect_header_rows(book, found),
            })
        }
        Job::Preview { generation, spec } => {
            let Some(source) = source
                .as_ref()
                .filter(|src| src.id == spec.source_id && src.path == spec.path)
            else {
                return Ok(Outcome::SourceChanged { generation });
            };
            let book = &source.book;
            let found = book
                .sheet(Some(&spec.sheet))
                .map_err(|err| err.to_string())?;
            let preview = preview_sheet(
                book,
                found,
                spec.leading,
                spec.key,
                spec.trailing,
                spec.by_columns,
            )
            .map_err(|err| err.to_string())?;
            Ok(Outcome::Preview {
                generation,
                spec,
                preview: Arc::new(preview),
            })
        }
        Job::Split {
            generation,
            source_id,
            request,
            cancel,
        } => {
            let Some(source) = source
                .as_ref()
                .filter(|src| src.id == source_id && src.path == request.input && src.unchanged())
            else {
                return Ok(Outcome::SourceChanged { generation });
            };
            let book = &source.book;
            let mut callback = |done: u32, total: u32, name: Option<&str>| {
                if let Ok(mut slot) = progress.lock() {
                    *slot = Some((done, total, name.map(str::to_string)));
                }
            };
            let output = split_book(book, &request, Some(&mut callback), Some(cancel.as_ref()))
                .map_err(|err| err.to_string())?;
            Ok(Outcome::Split {
                generation,
                files: output.files,
                warnings: output.warnings,
                titles: output.sheet_titles,
            })
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::preview::tests::minimal_xlsx_bytes;
    use std::fs;

    // Run jobs synchronously to choose exactly when a background result arrives.
    struct Harness {
        app: App,
        jobs: Receiver<Job>,
        results: Sender<Outcome>,
        source: Option<Source>,
        path: PathBuf,
    }

    impl Harness {
        fn new() -> Self {
            let dir = std::env::temp_dir().join(format!(
                "excel-splitter-gui-{}-{}",
                std::process::id(),
                SystemTime::now()
                    .duration_since(SystemTime::UNIX_EPOCH)
                    .unwrap()
                    .as_nanos()
            ));
            fs::create_dir(&dir).unwrap();
            let path = dir.join("A.xlsx");
            let bytes = minimal_xlsx_bytes(
                r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                <row r="1"><c r="A1" t="str"><v>部门</v></c><c r="B1" t="str"><v>金额</v></c></row>
                <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>100</v></c></row>
                <row r="3"><c r="A3" t="str"><v>乙</v></c><c r="B3"><v>200</v></c></row>
                </sheetData></worksheet>"#,
            );
            fs::write(&path, bytes).unwrap();
            let (job_tx, jobs) = mpsc::channel();
            let (results, result_rx) = mpsc::channel();
            let mut app = App::with_worker(
                dir.join("settings.json"),
                Settings::default(),
                job_tx,
                result_rx,
                ProgressSlot::default(),
            );
            app.set_input(path.clone());
            let mut harness = Self {
                app,
                jobs,
                results,
                source: None,
                path,
            };
            harness.process();
            harness.process();
            assert!(harness.app.is_ready());
            harness
        }

        fn process(&mut self) {
            let outcome = run_job(
                self.jobs.try_recv().unwrap(),
                &mut self.source,
                &self.app.progress,
            )
            .unwrap();
            self.results.send(outcome).unwrap();
            self.app.poll(&egui::Context::default());
        }
    }

    impl Drop for Harness {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(self.path.parent().unwrap());
        }
    }

    #[test]
    fn edited_input_and_rules_block_start_even_before_preview_dispatch() {
        let mut h = Harness::new();
        h.app.input = h.path.with_file_name("B.xlsx").display().to_string();
        h.app.start_split();
        assert!(h.jobs.try_recv().is_err());
        h.app.input = h.path.display().to_string();
        h.app.key_column = "2".into();
        assert!(!h.app.is_ready());
        h.app.queue_preview();
        h.app.start_split();
        assert!(h.jobs.try_recv().is_err());
        h.app.send_preview();
        h.process();
        assert!(h.app.is_ready());
        assert_eq!(h.app.selected_names(), ["100", "200"]);
    }

    #[test]
    fn invalid_parameters_and_reload_discard_pending_and_late_previews() {
        let mut h = Harness::new();
        h.app.send_preview();
        h.app.key_column.clear();
        h.app.queue_preview();
        h.app.send_preview(); // Invalid text must also supersede the in-flight job.
        h.process();
        assert!(h.app.preview.is_none());
        assert!(!h.app.busy);
        h.app.key_column = "1".into();
        h.app.queue_preview();
        let prior_id = h.app.source_id;
        h.app.set_input(h.path.clone());
        assert!(h.app.preview_at.is_none());
        assert!(h.app.source_id.is_none());
        h.app.queue_preview(); // A change while loading cannot supersede Load.
        h.process();
        h.process();
        assert_ne!(prior_id, h.app.source_id);
        assert!(h.app.is_ready());
    }

    #[test]
    fn split_uses_selected_groups_from_the_current_preview() {
        let mut h = Harness::new();
        h.app.excluded.insert("甲".into());
        h.app.start_split();
        h.process();
        assert!(!h.app.splitting);
        let dir = Path::new(&h.app.output);
        assert!(!dir.join("A_甲.xlsx").exists());
        let book = load_for_split(&dir.join("A_乙.xlsx")).unwrap();
        let sheet = book.sheet(None).unwrap();
        assert_eq!(sheet.max_row, 2);
        assert_eq!(
            book.cell_value(sheet, 2, 1).group_text().as_deref(),
            Some("乙")
        );
    }

    #[test]
    fn changed_source_blocks_split_even_with_same_size_and_timestamp() {
        let mut h = Harness::new();
        let time = h.path.metadata().unwrap().modified().unwrap();
        let mut bytes = fs::read(&h.path).unwrap();
        bytes[0] ^= 1;
        fs::write(&h.path, bytes).unwrap();
        fs::OpenOptions::new()
            .write(true)
            .open(&h.path)
            .unwrap()
            .set_modified(time)
            .unwrap();
        h.app.start_split();
        h.process();
        assert!(!h.app.is_ready());
        assert!(!h.app.splitting);
        assert!(h.app.source_id.is_none());
        assert!(h.app.status.contains("重新读取"));
        assert!(!Path::new(&h.app.output).exists());
    }
}
