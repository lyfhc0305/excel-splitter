//! Chinese desktop interface. Reading, preview and splitting run on a worker thread so the
//! window stays responsive. Choices are stored in the same settings file as the Python tool.

use crate::names::{
    plan_file_names, plan_sheet_titles, safe_file_name, unique_name, validate_name_template,
    DEFAULT_NAME_TEMPLATE,
};
use crate::preview::{preview_sheet, Preview};
use crate::refs::column_letter;
use crate::settings::{load_settings, save_settings, settings_path, Settings};
use crate::split::{load_for_split, reserved_names, split_book, SplitRequest};
use crate::xlsx::Book;
use eframe::egui;
use std::collections::HashSet;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{self, Receiver, Sender};
use std::sync::Arc;
use std::time::{Duration, Instant, SystemTime};

const FONT: &[u8] = include_bytes!("../assets/fonts/DroidSansFallbackFull.ttf");

type ProgressSlot = Arc<std::sync::Mutex<Option<(u32, u32, Option<String>)>>>;

enum Job {
    Load {
        path: PathBuf,
        force: bool,
        generation: u64,
    },
    Preview {
        generation: u64,
        sheet: String,
        by_columns: bool,
        leading: u32,
        key: u32,
        trailing: u32,
    },
    Split {
        request: SplitRequest,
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
    },
    Preview {
        generation: u64,
        preview: Preview,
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

struct Cache {
    key: Option<(PathBuf, u128, u64)>,
    book: Option<Arc<Book>>,
}

impl Cache {
    fn get(&mut self, path: &Path, force: bool) -> Result<Arc<Book>, String> {
        let meta = path
            .metadata()
            .map_err(|_| format!("找不到输入文件：{}", path.display()))?;
        let modified = meta
            .modified()
            .ok()
            .and_then(|time| time.duration_since(SystemTime::UNIX_EPOCH).ok())
            .map(|d| d.as_nanos())
            .unwrap_or(0);
        let key = (path.to_path_buf(), modified, meta.len());
        if !force && self.key.as_ref() == Some(&key) {
            if let Some(book) = &self.book {
                return Ok(Arc::clone(book));
            }
        }
        let book = Arc::new(load_for_split(path).map_err(|err| err.to_string())?);
        self.key = Some(key);
        self.book = Some(Arc::clone(&book));
        Ok(book)
    }
}

pub fn run() -> eframe::Result<()> {
    let options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default()
            .with_inner_size([1180.0, 780.0])
            .with_min_inner_size([980.0, 640.0])
            .with_title("Excel 拆表工具"),
        ..Default::default()
    };
    eframe::run_native(
        "Excel 拆表工具",
        options,
        Box::new(|cc| {
            install_font(cc);
            Ok(Box::new(App::new()))
        }),
    )
}

fn install_font(cc: &eframe::CreationContext) {
    let mut fonts = egui::FontDefinitions::default();
    fonts.font_data.insert(
        "cjk".to_owned(),
        std::sync::Arc::new(egui::FontData::from_static(FONT)),
    );
    for family in [egui::FontFamily::Proportional, egui::FontFamily::Monospace] {
        fonts
            .families
            .entry(family)
            .or_default()
            .push("cjk".to_owned());
    }
    cc.egui_ctx.set_fonts(fonts);
    let mut style = (*cc.egui_ctx.style()).clone();
    for (text, size) in [
        (egui::TextStyle::Body, 15.0),
        (egui::TextStyle::Button, 15.0),
        (egui::TextStyle::Heading, 20.0),
        (egui::TextStyle::Small, 13.0),
        (egui::TextStyle::Monospace, 14.0),
    ] {
        style
            .text_styles
            .insert(text, egui::FontId::proportional(size));
    }
    cc.egui_ctx.set_style(style);
}

struct App {
    settings_path: PathBuf,
    input: String,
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
    preview: Option<Preview>,
    excluded: HashSet<String>,
    status: String,
    busy: bool,
    splitting: bool,
    split_generation: Option<u64>,
    plan_dirty: bool,
    cancel: Arc<AtomicBool>,
    progress: ProgressSlot,
    dialog: Option<(String, String)>,
    help: bool,
    ask_open: Option<PathBuf>,
    plan_text: String,
    planned: Vec<(String, String)>,
    workbook_name: String,
    naming_error: Option<String>,
    job_tx: Sender<Job>,
    result_rx: Receiver<Outcome>,
    generation: u64,
    preview_at: Option<Instant>,
    loaded_info: String,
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
        Self {
            settings_path: path,
            input: String::new(),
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
            excluded: HashSet::new(),
            status: "先选择 Excel 文件，界面会自动读取工作表并生成预览。".into(),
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
            planned: Vec::new(),
            workbook_name: String::new(),
            naming_error: None,
            job_tx,
            result_rx,
            generation: 0,
            preview_at: None,
            loaded_info: "尚未选择文件".into(),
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

    fn choose_input(&mut self) {
        let mut dialog = rfd::FileDialog::new()
            .set_title("选择待拆分的 Excel 文件")
            .add_filter("Excel 文件", &["xlsx", "xlsm", "xltx", "xltm", "xls", "et"]);
        if !self.last_dir.is_empty() {
            dialog = dialog.set_directory(&self.last_dir);
        }
        if let Some(path) = dialog.pick_file() {
            self.set_input(path);
        }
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
        self.input = path.display().to_string();
        self.excluded.clear();
        self.preview = None;
        self.plan_dirty = true;
        self.generation += 1;
        self.busy = true;
        self.status = "正在读取文件……".into();
        let _ = self.job_tx.send(Job::Load {
            path,
            force: true,
            generation: self.generation,
        });
    }

    fn choose_output(&mut self) {
        let start = if self.output.trim().is_empty() {
            self.last_dir.clone()
        } else {
            self.output.clone()
        };
        if let Some(path) = rfd::FileDialog::new()
            .set_title("选择输出目录")
            .set_directory(start)
            .pick_folder()
        {
            self.output = path.display().to_string();
            self.output_auto = false;
            self.plan_dirty = true;
        }
    }

    fn queue_preview(&mut self) {
        if self.input.is_empty() || self.sheet.is_empty() || self.splitting {
            return;
        }
        self.preview_at = Some(Instant::now() + Duration::from_millis(300));
    }

    fn send_preview(&mut self) {
        self.preview_at = None;
        let Some((leading, trailing, key)) = self.numbers() else {
            self.status = "拆分参数必须填写整数。".into();
            self.preview = None;
            return;
        };
        self.generation += 1;
        self.busy = true;
        self.status = "正在生成预览……".into();
        let _ = self.job_tx.send(Job::Preview {
            generation: self.generation,
            sheet: self.sheet.clone(),
            by_columns: self.mode_row,
            leading,
            key,
            trailing,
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

    fn refresh_plan(&mut self) {
        let Some(preview) = &self.preview else {
            self.plan_text.clear();
            self.planned.clear();
            self.naming_error = None;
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
        if self.single {
            let safe = safe_file_name(stem, 80);
            let mut used = reserved.iter().cloned().collect::<HashSet<_>>();
            self.workbook_name = unique_name(&format!("{safe}_拆分"), &mut used, ".xlsx");
            let titles = plan_sheet_titles(&selected);
            self.planned = selected.iter().cloned().zip(titles).collect();
            self.naming_error = None;
        } else if let Err(err) = validate_name_template(&self.template) {
            self.naming_error = Some(err.to_string());
            self.planned.clear();
        } else {
            self.naming_error = None;
            self.planned = plan_file_names(
                &self.template,
                stem,
                &preview.sheet_title,
                &selected,
                reserved.iter().cloned(),
            )
            .unwrap_or_default()
            .into_iter()
            .zip(selected)
            .map(|(file, name)| (name, file))
            .collect();
        }
        let count = self.selected_names().len();
        self.plan_text = if self
            .preview
            .as_ref()
            .is_some_and(|item| item.split_objects.is_empty())
        {
            String::new()
        } else if count == 0 {
            "未选择拆分对象".into()
        } else if self.single {
            format!("将生成 1 个工作簿（{count} 个工作表）")
        } else {
            format!("将生成 {count} 个文件")
        };
    }

    fn start_split(&mut self) {
        if self.splitting {
            return;
        }
        if self.input.trim().is_empty() {
            self.dialog = Some(("缺少文件".into(), "请先选择待拆分的 Excel 文件。".into()));
            return;
        }
        let Some((leading, trailing, key)) = self.numbers() else {
            self.dialog = Some((
                "参数错误".into(),
                "固定行列数和关键行列序号必须是整数。".into(),
            ));
            return;
        };
        if !self.single {
            if let Err(err) = validate_name_template(&self.template) {
                self.dialog = Some(("文件命名规则有误".into(), err.to_string()));
                return;
            }
        }
        let selected = self.selected_names();
        if self.preview.is_some() && selected.is_empty() {
            self.dialog = Some(("未选择拆分对象".into(), "请至少勾选一个拆分对象。".into()));
            return;
        }
        let groups = if self.excluded.is_empty() {
            None
        } else {
            Some(selected)
        };
        self.cancel.store(false, Ordering::Relaxed);
        if let Ok(mut slot) = self.progress.lock() {
            *slot = None;
        }
        self.splitting = true;
        self.busy = true;
        self.generation += 1;
        self.split_generation = Some(self.generation);
        self.status = "正在准备拆分……".into();
        let cancel = Arc::clone(&self.cancel);
        let _ = self.job_tx.send(Job::Split {
            generation: self.generation,
            cancel,
            request: SplitRequest {
                input: PathBuf::from(&self.input),
                sheet: Some(self.sheet.clone()).filter(|text| !text.is_empty()),
                by_columns: self.mode_row,
                leading,
                key,
                trailing,
                output_dir: Some(PathBuf::from(self.output.trim()))
                    .filter(|path| !path.as_os_str().is_empty()),
                groups,
                name_template: Some(self.template.clone()),
                single_workbook: self.single,
            },
        });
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
            ctx.request_repaint_after(Duration::from_millis(80));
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
                } if generation == self.generation => {
                    self.busy = false;
                    self.sheets = sheets;
                    if !self.sheets.iter().any(|name| name == &self.sheet) {
                        self.sheet = self.sheets.first().cloned().unwrap_or_default();
                    }
                    self.loaded_info = format!("{} · {rows} 行 × {cols} 列", self.sheet);
                    self.send_preview();
                }
                Outcome::Preview {
                    generation,
                    preview,
                } if generation == self.generation => {
                    self.busy = false;
                    self.loaded_info = format!(
                        "{} · {} 行 × {} 列",
                        preview.sheet_title, preview.max_row, preview.max_column
                    );
                    let names: HashSet<String> = preview
                        .split_objects
                        .iter()
                        .map(|(name, _)| name.clone())
                        .collect();
                    self.excluded.retain(|name| names.contains(name));
                    let blank = preview.blank_group.clone();
                    let unit = if self.mode_row { "列" } else { "行" };
                    let blank_text = if blank.is_some() {
                        "（含空白关键字分组）"
                    } else {
                        ""
                    };
                    self.status = format!(
                        "共 {} {unit}数据，分为 {} 组{blank_text}。预览只显示部分行列，拆分时处理整张工作表。",
                        preview.data_count,
                        preview.split_objects.len()
                    );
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
                                titles.len()
                            )
                        } else {
                            format!("已生成 {} 个文件", files.len())
                        };
                        if warnings.is_empty() {
                            self.status = format!("{summary}。");
                        } else {
                            self.status = format!(
                                "{summary}，其中 {} 处含引用错误，请核对。",
                                warnings.len()
                            );
                        }
                        let mut message = format!("{summary}。\n公式将在 Excel/WPS 打开时重算。");
                        if !warnings.is_empty() {
                            message.push_str("\n\n需要核对的公式：\n");
                            message.push_str(
                                &warnings
                                    .iter()
                                    .take(8)
                                    .cloned()
                                    .collect::<Vec<_>>()
                                    .join("\n"),
                            );
                        }
                        self.dialog = Some(("拆分完成".into(), message));
                        self.ask_open = parent;
                    }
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
                            self.status = message;
                        } else if was_split {
                            self.status = format!("拆分失败：{message}");
                            self.dialog = Some(("拆分失败".into(), message));
                        } else {
                            self.status = format!("读取失败：{message}");
                            self.preview = None;
                            self.plan_dirty = true;
                            self.dialog = Some(("读取失败".into(), message));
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
            if let Ok(slot) = self.progress.lock() {
                if let Some((done, total, name)) = slot.clone() {
                    self.status = match name {
                        Some(name) => format!("正在生成 {}/{}：{name}", done + 1, total),
                        None => "正在写入输出文件……".into(),
                    };
                }
            }
        }
    }
}

impl eframe::App for App {
    fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        self.poll(ctx);
        self.shortcuts(ctx);
        egui::TopBottomPanel::top("header").show(ctx, |ui| self.header(ui));
        egui::TopBottomPanel::bottom("status").show(ctx, |ui| self.status_bar(ui));
        egui::SidePanel::left("settings")
            .exact_width(360.0)
            .show(ctx, |ui| {
                egui::ScrollArea::vertical().show(ui, |ui| {
                    ui.add_enabled_ui(!self.splitting, |ui| self.sidebar(ui));
                });
            });
        egui::CentralPanel::default().show(ctx, |ui| {
            ui.add_enabled_ui(!self.splitting, |ui| self.workspace(ui));
        });
        if self.plan_dirty {
            self.plan_dirty = false;
            self.refresh_plan();
        }
        self.dialogs(ctx);
    }

    fn on_exit(&mut self, _gl: Option<&eframe::glow::Context>) {
        self.remember();
    }
}

impl App {
    fn shortcuts(&mut self, ctx: &egui::Context) {
        let mut open = false;
        let mut reload = false;
        let mut start = false;
        let mut cancel = false;
        ctx.input_mut(|input| {
            open = input.consume_key(egui::Modifiers::COMMAND, egui::Key::O);
            reload = input.key_pressed(egui::Key::F5);
            start = input.consume_key(egui::Modifiers::COMMAND, egui::Key::Enter);
            cancel = input.key_pressed(egui::Key::Escape);
        });
        if open && !self.splitting {
            self.choose_input();
        }
        if reload && !self.splitting && !self.input.is_empty() {
            self.set_input(PathBuf::from(&self.input));
        }
        if start && !self.splitting {
            self.start_split();
        }
        if cancel && self.splitting {
            self.cancel.store(true, Ordering::Relaxed);
            self.status = "正在取消，当前步骤完成后停止……".into();
        }
    }

    fn header(&mut self, ui: &mut egui::Ui) {
        ui.horizontal(|ui| {
            ui.heading("Excel 拆表工具");
            ui.label(
                "按关键列拆分数据行，或按关键行拆分数据列；保留样式、公式、合并单元格和打印设置",
            );
            if ui.button("使用说明").clicked() {
                self.help = true;
            }
        });
    }

    fn sidebar(&mut self, ui: &mut egui::Ui) {
        ui.heading("① 选择文件");
        ui.label("源文件");
        ui.horizontal(|ui| {
            let response = ui.add(egui::TextEdit::singleline(&mut self.input).desired_width(220.0));
            if response.lost_focus() && ui.input(|input| input.key_pressed(egui::Key::Enter)) {
                let path = PathBuf::from(self.input.trim());
                if path.is_file() {
                    self.set_input(path);
                }
            }
            if ui.button("选择…").clicked() {
                self.choose_input();
            }
        });
        ui.label("工作表");
        ui.horizontal(|ui| {
            let before = self.sheet.clone();
            egui::ComboBox::from_id_salt("sheet")
                .selected_text(if self.sheet.is_empty() {
                    "未选择"
                } else {
                    self.sheet.as_str()
                })
                .show_ui(ui, |ui| {
                    for name in self.sheets.clone() {
                        ui.selectable_value(&mut self.sheet, name.clone(), name);
                    }
                });
            if before != self.sheet {
                self.excluded.clear();
                self.queue_preview();
            }
            if ui
                .button("重新读取")
                .on_hover_text("重新读取文件（F5）")
                .clicked()
                && !self.input.is_empty()
            {
                self.set_input(PathBuf::from(&self.input));
            }
        });
        ui.label(&self.loaded_info);
        ui.separator();
        ui.label("输出到");
        ui.horizontal(|ui| {
            let before = self.output.clone();
            ui.add(egui::TextEdit::singleline(&mut self.output).desired_width(220.0));
            if before != self.output {
                self.output_auto = false;
                self.plan_dirty = true;
            }
            if ui.button("选择…").clicked() {
                self.choose_output();
            }
        });
        if ui.button("打开输出目录").clicked() {
            let path = PathBuf::from(self.output.trim());
            if path.is_dir() {
                Self::open_dir(&path);
            } else {
                self.dialog = Some((
                    "输出目录".into(),
                    format!("目录尚未创建：{}\n开始拆分后会自动创建。", path.display()),
                ));
            }
        }
        ui.add_space(8.0);
        ui.heading("② 拆分设置");
        let before = self.mode_row;
        ui.horizontal(|ui| {
            if ui
                .selectable_label(!self.mode_row, "按关键列拆分行")
                .clicked()
            {
                self.mode_row = false;
            }
            if ui
                .selectable_label(self.mode_row, "按关键行拆分列")
                .clicked()
            {
                self.mode_row = true;
            }
        });
        if before != self.mode_row {
            self.excluded.clear();
            self.queue_preview();
        }
        ui.label(if self.mode_row {
            "关键行相同的数据列放入同一个文件，左右固定列复制到每个文件。"
        } else {
            "关键列相同的数据行放入同一个文件，表头表尾复制到每个文件。"
        });
        self.parameters(ui);
        ui.add_space(8.0);
        ui.heading("说明");
        ui.label("✓ 只读取源文件，不会修改原表");
        ui.label("✓ 空白关键字单独成组，不会被遗漏");
        ui.label("✓ 可随时取消，失败不会留下半批文件");
        ui.label("快捷键：Ctrl+O 打开，F5 重新读取，Ctrl+Enter 开始，Esc 取消");
    }

    fn parameters(&mut self, ui: &mut egui::Ui) {
        let mut changed = false;
        if self.mode_row {
            changed |= number_row(ui, "左侧固定列", &mut self.header_cols);
            changed |= number_row(ui, "右侧固定列", &mut self.footer_cols);
            changed |= number_row(ui, "关键行", &mut self.key_row);
            if let Some(preview) = &self.preview {
                let before = self.key_row.clone();
                let selected = preview
                    .key_choices
                    .iter()
                    .find(|(row, _)| row.to_string() == self.key_row)
                    .map(|(_, label)| label.clone())
                    .unwrap_or_else(|| "按内容选择".into());
                egui::ComboBox::from_id_salt("key-row")
                    .selected_text(selected)
                    .show_ui(ui, |ui| {
                        for (row, label) in preview.key_choices.clone() {
                            ui.selectable_value(&mut self.key_row, row.to_string(), label);
                        }
                    });
                changed |= before != self.key_row;
            }
        } else {
            changed |= number_row(ui, "表头行数", &mut self.header_rows);
            changed |= number_row(ui, "表尾行数", &mut self.footer_rows);
            changed |= number_row(ui, "关键列", &mut self.key_column);
            if let Some(preview) = &self.preview {
                let before = self.key_column.clone();
                let selected = preview
                    .key_choices
                    .iter()
                    .find(|(column, _)| column.to_string() == self.key_column)
                    .map(|(_, label)| label.clone())
                    .unwrap_or_else(|| "按内容选择".into());
                egui::ComboBox::from_id_salt("key-col")
                    .selected_text(selected)
                    .show_ui(ui, |ui| {
                        for (column, label) in preview.key_choices.clone() {
                            ui.selectable_value(&mut self.key_column, column.to_string(), label);
                        }
                    });
                changed |= before != self.key_column;
            }
        }
        if changed {
            self.queue_preview();
        }
    }

    fn workspace(&mut self, ui: &mut egui::Ui) {
        ui.heading("表格预览");
        ui.label(if self.mode_row {
            "单击某一行设为关键行；右键单击列标题可设为左右固定列的分界。"
        } else {
            "单击列标题设为关键列；右键单击行可设为表头或表尾的分界。"
        });
        self.preview_table(ui);
        ui.separator();
        ui.heading("拆分对象");
        self.groups(ui);
    }

    fn preview_table(&mut self, ui: &mut egui::Ui) {
        let Some(preview) = self.preview.clone() else {
            ui.label("尚未选择文件。点击“选择…”或按 Ctrl+O 打开 Excel 文件。");
            return;
        };
        egui::ScrollArea::both().max_height(280.0).show(ui, |ui| {
            egui::Grid::new("preview").striped(true).show(ui, |ui| {
                ui.label("行");
                for (index, header) in preview.column_headers.iter().enumerate() {
                    let response = ui.add(egui::Label::new(header).sense(egui::Sense::click()));
                    if !self.mode_row && response.clicked() {
                        if let Some(column) = preview.preview_columns.get(index) {
                            self.key_column = column.to_string();
                            self.queue_preview();
                        }
                    }
                    response.context_menu(|ui| {
                        if let Some(column) = preview.preview_columns.get(index).copied() {
                            if self.mode_row {
                                let right = preview.max_column - column + 1;
                                if ui
                                    .button(format!(
                                        "左侧固定到 {} 列（共 {column} 列）",
                                        column_letter(column)
                                    ))
                                    .clicked()
                                {
                                    self.header_cols = column.to_string();
                                    self.queue_preview();
                                    ui.close_menu();
                                }
                                if ui
                                    .button(format!(
                                        "从 {} 列起固定到最右侧（共 {right} 列）",
                                        column_letter(column)
                                    ))
                                    .clicked()
                                {
                                    self.footer_cols = right.to_string();
                                    self.queue_preview();
                                    ui.close_menu();
                                }
                            } else if ui
                                .button(format!("设为关键列（{} 列）", column_letter(column)))
                                .clicked()
                            {
                                self.key_column = column.to_string();
                                self.queue_preview();
                                ui.close_menu();
                            }
                        }
                    });
                }
                ui.end_row();
                for row in &preview.preview_rows {
                    let label = match (row.kind, row.row_no) {
                        ("keyrow", Some(number)) => format!("★ {number}"),
                        (_, Some(number)) => number.to_string(),
                        _ => "⋯".into(),
                    };
                    let color = match row.kind {
                        "header" => egui::Color32::from_rgb(180, 120, 20),
                        "footer" => egui::Color32::from_rgb(22, 130, 70),
                        "keyrow" => egui::Color32::from_rgb(180, 40, 40),
                        "gap" => egui::Color32::GRAY,
                        _ => ui.visuals().text_color(),
                    };
                    let response = ui.add(
                        egui::Label::new(egui::RichText::new(label).color(color))
                            .sense(egui::Sense::click()),
                    );
                    if self.mode_row {
                        if let Some(number) = row.row_no {
                            if response.clicked() {
                                self.key_row = number.to_string();
                                self.queue_preview();
                            }
                        }
                    }
                    if let Some(number) = row.row_no {
                        response.context_menu(|ui| {
                            if !self.mode_row {
                                let bottom = preview.max_row - number + 1;
                                if ui
                                    .button(format!("表头到第 {number} 行为止（共 {number} 行）"))
                                    .clicked()
                                {
                                    self.header_rows = number.to_string();
                                    self.queue_preview();
                                    ui.close_menu();
                                }
                                if ui
                                    .button(format!("表尾从第 {number} 行开始（共 {bottom} 行）"))
                                    .clicked()
                                {
                                    self.footer_rows = bottom.to_string();
                                    self.queue_preview();
                                    ui.close_menu();
                                }
                                if ui.button("设为关键列仍请单击列标题").clicked() {
                                    ui.close_menu();
                                }
                            } else if ui.button(format!("设为关键行（第 {number} 行）")).clicked()
                            {
                                self.key_row = number.to_string();
                                self.queue_preview();
                                ui.close_menu();
                            }
                        });
                    }
                    for value in &row.values {
                        ui.label(value);
                    }
                    ui.end_row();
                }
            });
        });
    }

    fn groups(&mut self, ui: &mut egui::Ui) {
        let Some(preview) = self.preview.clone() else {
            ui.label("生成预览后，在这里勾选需要输出的拆分对象。");
            return;
        };
        ui.horizontal(|ui| {
            if ui.button("全选").clicked() {
                self.excluded.clear();
                self.plan_dirty = true;
            }
            if ui.button("全不选").clicked() {
                self.excluded = preview
                    .split_objects
                    .iter()
                    .map(|(name, _)| name.clone())
                    .collect();
                self.plan_dirty = true;
            }
            if ui.button("反选").clicked() {
                let all: HashSet<String> = preview
                    .split_objects
                    .iter()
                    .map(|(name, _)| name.clone())
                    .collect();
                self.excluded = all.difference(&self.excluded).cloned().collect();
                self.plan_dirty = true;
            }
            let selected = self.selected_names();
            let unit = if self.mode_row { "列" } else { "行" };
            let total: usize = preview
                .split_objects
                .iter()
                .filter(|(name, _)| selected.iter().any(|item| item == name))
                .map(|(_, count)| *count)
                .sum();
            ui.label(format!(
                "共 {} 组 · 已选 {} 组 · {total} {unit}",
                preview.split_objects.len(),
                selected.len()
            ));
        });
        egui::ScrollArea::vertical()
            .max_height(220.0)
            .show(ui, |ui| {
                for (name, count) in &preview.split_objects {
                    let mut on = !self.excluded.contains(name);
                    let output = if !on {
                        "不输出".to_string()
                    } else {
                        self.planned
                            .iter()
                            .find(|(item, _)| item == name)
                            .map(|(_, file)| file.clone())
                            .unwrap_or_default()
                    };
                    let unit = if self.mode_row { "列" } else { "行" };
                    if ui
                        .checkbox(&mut on, format!("{name}    {count} {unit}    {output}"))
                        .changed()
                    {
                        if on {
                            self.excluded.remove(name);
                        } else {
                            self.excluded.insert(name.clone());
                        }
                        self.plan_dirty = true;
                    }
                }
            });
        ui.horizontal(|ui| {
            if ui
                .selectable_label(!self.single, "每个对象一个文件")
                .clicked()
                && self.single
            {
                self.single = false;
                self.plan_dirty = true;
            }
            if ui
                .selectable_label(self.single, "合并为一个工作簿")
                .clicked()
                && !self.single
            {
                self.single = true;
                self.plan_dirty = true;
            }
        });
        if self.single {
            ui.label(format!("{}（每个对象一个工作表）", self.workbook_name));
        } else {
            ui.horizontal(|ui| {
                ui.label("文件命名");
                let before = self.template.clone();
                ui.add(egui::TextEdit::singleline(&mut self.template).desired_width(280.0));
                if before != self.template {
                    self.plan_dirty = true;
                }
            });
            ui.label("可用 {文件名}、{关键字}、{序号}、{工作表}");
            if let Some(error) = &self.naming_error {
                ui.colored_label(egui::Color32::from_rgb(190, 40, 40), error);
            }
        }
    }

    fn status_bar(&mut self, ui: &mut egui::Ui) {
        ui.horizontal(|ui| {
            ui.label(&self.status);
            if self.splitting {
                let fraction = self
                    .progress
                    .lock()
                    .ok()
                    .and_then(|slot| slot.clone())
                    .map(|(done, total, _)| done as f32 / total.max(1) as f32)
                    .unwrap_or(0.0);
                ui.add(egui::ProgressBar::new(fraction).desired_width(180.0));
                if ui.button("取消").clicked() {
                    self.cancel.store(true, Ordering::Relaxed);
                    self.status = "正在取消，当前步骤完成后停止……".into();
                }
            } else {
                ui.label(&self.plan_text);
                let ready = !self.input.trim().is_empty()
                    && self.naming_error.is_none()
                    && self.preview.is_some()
                    && !self.selected_names().is_empty();
                ui.add_enabled_ui(ready, |ui| {
                    if ui.button("开始拆分").clicked() {
                        self.start_split();
                    }
                });
            }
        });
    }

    fn dialogs(&mut self, ctx: &egui::Context) {
        if self.help {
            egui::Window::new("使用说明").collapsible(false).show(ctx, |ui| {
                ui.label("1. 选择 Excel 文件和工作表。\n2. 选择拆分方式，设置表头、表尾或左右固定列，以及关键列或关键行。\n3. 勾选要输出的分组，确认输出目录、输出方式和文件命名。\n4. 点击“开始拆分”。可以取消，未完成的拆分不会留下输出文件。\n\n预览只显示部分行列，拆分时处理整张工作表。公式由 Excel/WPS 打开时重算。\n.xls 和旧版 .et 需要本机安装 LibreOffice，或在 Windows 上安装 Excel/WPS。");
                if ui.button("关闭").clicked() {
                    self.help = false;
                }
            });
        }
        if let Some((title, message)) = self.dialog.clone() {
            egui::Window::new(title).collapsible(false).show(ctx, |ui| {
                ui.label(message);
                ui.horizontal(|ui| {
                    if let Some(path) = &self.ask_open {
                        if ui.button("打开输出目录").clicked() {
                            Self::open_dir(path);
                            self.dialog = None;
                            self.ask_open = None;
                        }
                    }
                    if ui.button("确定").clicked() {
                        self.dialog = None;
                        self.ask_open = None;
                    }
                });
            });
        }
    }
}

fn number_row(ui: &mut egui::Ui, label: &str, value: &mut String) -> bool {
    let mut changed = false;
    ui.horizontal(|ui| {
        ui.label(label);
        let parsed = value.trim().parse::<i32>().unwrap_or(0);
        let mut number = parsed;
        if ui
            .add(
                egui::DragValue::new(&mut number)
                    .range(0..=1_048_576)
                    .speed(0.2),
            )
            .changed()
        {
            *value = number.max(0).to_string();
            changed = true;
        }
        if ui
            .add(egui::TextEdit::singleline(value).desired_width(70.0))
            .changed()
        {
            changed = true;
        }
    });
    changed
}

fn worker(jobs: Receiver<Job>, results: Sender<Outcome>, progress: ProgressSlot) {
    let mut cache = Cache {
        key: None,
        book: None,
    };
    let mut cached_path: Option<PathBuf> = None;
    while let Ok(job) = jobs.recv() {
        match job {
            Job::Load {
                path,
                force,
                generation,
            } => match cache.get(&path, force) {
                Ok(book) => {
                    cached_path = Some(path);
                    let sheet = book.sheet(None);
                    let (rows, cols) = sheet
                        .map(|item| (item.max_row, item.max_col))
                        .unwrap_or((0, 0));
                    let _ = results.send(Outcome::Loaded {
                        generation,
                        sheets: book.sheet_names(),
                        rows,
                        cols,
                    });
                }
                Err(message) => {
                    let _ = results.send(Outcome::Failed {
                        generation,
                        message,
                    });
                }
            },
            Job::Preview {
                generation,
                sheet,
                by_columns,
                leading,
                key,
                trailing,
            } => {
                let Some(path) = cached_path.clone() else {
                    let _ = results.send(Outcome::Failed {
                        generation,
                        message: "请先选择文件。".into(),
                    });
                    continue;
                };
                match cache.get(&path, false) {
                    Ok(book) => match book.sheet(Some(&sheet)) {
                        Ok(found) => {
                            match preview_sheet(&book, found, leading, key, trailing, by_columns) {
                                Ok(preview) => {
                                    let _ = results.send(Outcome::Preview {
                                        generation,
                                        preview,
                                    });
                                }
                                Err(err) => {
                                    let _ = results.send(Outcome::Failed {
                                        generation,
                                        message: err.to_string(),
                                    });
                                }
                            }
                        }
                        Err(err) => {
                            let _ = results.send(Outcome::Failed {
                                generation,
                                message: err.to_string(),
                            });
                        }
                    },
                    Err(message) => {
                        let _ = results.send(Outcome::Failed {
                            generation,
                            message,
                        });
                    }
                }
            }
            Job::Split {
                request,
                generation,
                cancel,
            } => match cache.get(&request.input, false) {
                Ok(book) => {
                    let mut callback = |done: u32, total: u32, name: Option<&str>| {
                        if let Ok(mut slot) = progress.lock() {
                            *slot = Some((done, total, name.map(str::to_string)));
                        }
                    };
                    match split_book(&book, &request, Some(&mut callback), Some(cancel.as_ref())) {
                        Ok(output) => {
                            let _ = results.send(Outcome::Split {
                                generation,
                                files: output.files,
                                warnings: output.warnings,
                                titles: output.sheet_titles,
                            });
                        }
                        Err(err) => {
                            let _ = results.send(Outcome::Failed {
                                generation,
                                message: err.to_string(),
                            });
                        }
                    }
                }
                Err(message) => {
                    let _ = results.send(Outcome::Failed {
                        generation,
                        message,
                    });
                }
            },
        }
    }
}
