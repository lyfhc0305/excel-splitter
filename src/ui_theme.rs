//! Crisp light desktop visual language, unified CJK typography (Regular + Bold),
//! and reusable styled widgets for Excel 拆表工具.

use eframe::egui::{
    self, pos2, style::ScrollStyle, text::LayoutJob, vec2, Align2, Color32, CornerRadius,
    CursorIcon, FontData, FontDefinitions, FontFamily, FontId, Frame, Galley, Id, Margin, Order,
    Pos2, Rect, Response, RichText, Sense, Shadow, Stroke, StrokeKind, TextFormat, TextStyle,
    Theme, Ui, Visuals, WidgetInfo, WidgetType,
};
use std::sync::Arc;

const FALLBACK_FONT: &[u8] = include_bytes!("../assets/fonts/DroidSansFallbackFull.ttf");
const BOLD_FAMILY_NAME: &str = "bold";

const fn rgb(r: u8, g: u8, b: u8) -> Color32 {
    Color32::from_rgb(r, g, b)
}

#[derive(Clone, Copy)]
pub struct Palette {
    pub bg: Color32,
    pub surface: Color32,
    pub subtle: Color32,
    pub raised: Color32,
    pub input: Color32,
    pub hover: Color32,
    pub pressed: Color32,
    pub border: Color32,
    pub border_strong: Color32,
    pub separator: Color32,
    pub text: Color32,
    pub text_2: Color32,
    pub muted: Color32,
    pub faint: Color32,
    pub accent: Color32,
    pub accent_hover: Color32,
    pub accent_pressed: Color32,
    pub accent_soft: Color32,
    pub accent_soft_hover: Color32,
    pub on_accent: Color32,
    pub success: Color32,
    pub success_soft: Color32,
    pub warning: Color32,
    pub warning_soft: Color32,
    pub danger: Color32,
    pub danger_soft: Color32,
    pub danger_soft_hover: Color32,
    // Semantic preview table colors
    pub row_header: Color32,
    pub row_header_edge: Color32,
    pub row_header_text: Color32,
    pub row_footer: Color32,
    pub row_footer_edge: Color32,
    pub row_footer_text: Color32,
    pub row_key: Color32,
    pub row_key_edge: Color32,
    pub row_key_text: Color32,
    pub col_key: Color32,
    pub col_key_header: Color32,
    pub col_key_text: Color32,
    pub col_fixed: Color32,
    pub col_fixed_header: Color32,
    pub col_fixed_text: Color32,
    pub row_stripe: Color32,
    pub table_header: Color32,
    pub shadow: Color32,
    pub shadow_strong: Color32,
    pub backdrop: Color32,
}

pub const PAL: Palette = Palette {
    bg: rgb(0xF1, 0xF5, 0xF9),
    surface: rgb(0xFF, 0xFF, 0xFF),
    subtle: rgb(0xEE, 0xF2, 0xF6),
    raised: rgb(0xFF, 0xFF, 0xFF),
    input: rgb(0xF8, 0xFA, 0xFC),
    hover: rgb(0xF1, 0xF5, 0xF9),
    pressed: rgb(0xE2, 0xE8, 0xF0),
    border: rgb(0xE2, 0xE8, 0xF0),
    border_strong: rgb(0xCB, 0xD5, 0xE1),
    separator: rgb(0xE8, 0xED, 0xF4),
    text: rgb(0x0F, 0x17, 0x2A),
    text_2: rgb(0x33, 0x41, 0x55),
    muted: rgb(0x64, 0x74, 0x8B),
    faint: rgb(0x94, 0xA3, 0xB8),
    accent: rgb(0x25, 0x63, 0xEB),
    accent_hover: rgb(0x1D, 0x4E, 0xD8),
    accent_pressed: rgb(0x1E, 0x40, 0xAF),
    accent_soft: rgb(0xEF, 0xF6, 0xFF),
    accent_soft_hover: rgb(0xDB, 0xEA, 0xFE),
    on_accent: rgb(0xFF, 0xFF, 0xFF),
    success: rgb(0x16, 0xA3, 0x4A),
    success_soft: rgb(0xDC, 0xFC, 0xE7),
    warning: rgb(0xD9, 0x77, 0x06),
    warning_soft: rgb(0xFE, 0xF3, 0xC7),
    danger: rgb(0xDC, 0x26, 0x26),
    danger_soft: rgb(0xFE, 0xE2, 0xE2),
    danger_soft_hover: rgb(0xFE, 0xCA, 0xCA),
    row_header: rgb(0xFE, 0xF3, 0xC7),
    row_header_edge: rgb(0xF5, 0x9E, 0x0B),
    row_header_text: rgb(0x92, 0x40, 0x0E),
    row_footer: rgb(0xDC, 0xFC, 0xE7),
    row_footer_edge: rgb(0x22, 0xC5, 0x5E),
    row_footer_text: rgb(0x16, 0x65, 0x34),
    row_key: rgb(0xFE, 0xE2, 0xE2),
    row_key_edge: rgb(0xEF, 0x44, 0x44),
    row_key_text: rgb(0x99, 0x1B, 0x1B),
    col_key: rgb(0xDB, 0xEA, 0xFE),
    col_key_header: rgb(0xDB, 0xEA, 0xFE),
    col_key_text: rgb(0x1D, 0x4E, 0xD8),
    col_fixed: rgb(0xF1, 0xF5, 0xF9),
    col_fixed_header: rgb(0xE2, 0xE8, 0xF0),
    col_fixed_text: rgb(0x47, 0x55, 0x69),
    row_stripe: rgb(0xF8, 0xFA, 0xFC),
    table_header: rgb(0xF8, 0xFA, 0xFC),
    shadow: Color32::from_black_alpha(10),
    shadow_strong: Color32::from_black_alpha(44),
    backdrop: Color32::from_black_alpha(72),
};

pub fn bold_family() -> FontFamily {
    FontFamily::Name(BOLD_FAMILY_NAME.into())
}

pub fn body(size: f32) -> FontId {
    FontId::proportional(size)
}

pub fn bold(size: f32) -> FontId {
    FontId::new(size, bold_family())
}

fn load_system_font(path: &str, preferred_index: u32) -> Option<FontData> {
    let bytes = std::fs::read(path).ok()?;
    if bytes.len() < 12 {
        return None;
    }
    let index = if &bytes[0..4] == b"ttcf" {
        let count = u32::from_be_bytes([bytes[8], bytes[9], bytes[10], bytes[11]]);
        if count == 0 {
            return None;
        }
        if preferred_index < count {
            preferred_index
        } else {
            0
        }
    } else {
        0
    };
    let mut data = FontData::from_owned(bytes);
    data.index = index;
    Some(data)
}

fn first_system_font(candidates: &[(&str, u32)]) -> Option<FontData> {
    for &(path, index) in candidates {
        if let Some(data) = load_system_font(path, index) {
            return Some(data);
        }
    }
    None
}

fn build_fonts() -> FontDefinitions {
    #[cfg(target_os = "windows")]
    const REGULAR_CANDIDATES: &[(&str, u32)] = &[
        (r"C:\Windows\Fonts\msyh.ttc", 1),
        (r"C:\Windows\Fonts\msyh.ttc", 0),
        (r"C:\Windows\Fonts\Deng.ttf", 0),
        (r"C:\Windows\Fonts\simhei.ttf", 0),
    ];
    #[cfg(target_os = "windows")]
    const BOLD_CANDIDATES: &[(&str, u32)] = &[
        (r"C:\Windows\Fonts\msyhbd.ttc", 1),
        (r"C:\Windows\Fonts\msyhbd.ttc", 0),
        (r"C:\Windows\Fonts\Dengb.ttf", 0),
    ];

    #[cfg(target_os = "macos")]
    const REGULAR_CANDIDATES: &[(&str, u32)] = &[
        ("/System/Library/Fonts/PingFang.ttc", 2),
        ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
        ("/System/Library/Fonts/STHeiti Medium.ttc", 0),
    ];
    #[cfg(target_os = "macos")]
    const BOLD_CANDIDATES: &[(&str, u32)] = &[
        ("/System/Library/Fonts/Hiragino Sans GB.ttc", 2),
        ("/System/Library/Fonts/STHeiti Medium.ttc", 0),
    ];

    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    const REGULAR_CANDIDATES: &[(&str, u32)] = &[
        ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
        ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2),
        ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0),
        ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0),
    ];
    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    const BOLD_CANDIDATES: &[(&str, u32)] = &[
        ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2),
        ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2),
    ];

    let mut fonts = FontDefinitions::default();
    let regular = first_system_font(REGULAR_CANDIDATES)
        .unwrap_or_else(|| FontData::from_static(FALLBACK_FONT));
    let bold_font = first_system_font(BOLD_CANDIDATES);

    // Drop egui's bundled Ubuntu-Light and Hack so Chinese, Latin, and numbers
    // share one cohesive typeface with aligned baselines, keeping only emoji/symbol fallbacks.
    fonts.font_data.remove("Ubuntu-Light");
    fonts.font_data.remove("Hack");
    let fallbacks: Vec<String> = fonts
        .families
        .get(&FontFamily::Proportional)
        .into_iter()
        .flatten()
        .filter(|name| name.as_str() != "Ubuntu-Light" && name.as_str() != "Hack")
        .cloned()
        .collect();

    fonts
        .font_data
        .insert("ui-regular".to_owned(), Arc::new(regular));

    let mut proportional = vec!["ui-regular".to_owned()];
    proportional.extend(fallbacks.iter().cloned());

    let mut bold_chain = Vec::with_capacity(fallbacks.len() + 2);
    if let Some(bf) = bold_font {
        fonts.font_data.insert("ui-bold".to_owned(), Arc::new(bf));
        bold_chain.push("ui-bold".to_owned());
    }
    bold_chain.push("ui-regular".to_owned());
    bold_chain.extend(fallbacks.iter().cloned());

    let mut mono = vec!["ui-regular".to_owned()];
    mono.extend(fallbacks);

    fonts
        .families
        .insert(FontFamily::Proportional, proportional);
    fonts.families.insert(bold_family(), bold_chain);
    fonts.families.insert(FontFamily::Monospace, mono);
    fonts
}

pub fn configure(ctx: &egui::Context) {
    ctx.set_fonts(build_fonts());
    ctx.options_mut(|o| {
        o.theme_preference = egui::ThemePreference::Light;
        o.preload_font_glyphs = false;
    });
    ctx.style_mut_of(Theme::Light, apply_light_style);
    ctx.style_mut_of(Theme::Dark, apply_light_style);
}

fn apply_light_style(style: &mut egui::Style) {
    let p = &PAL;
    style.text_styles = [
        (TextStyle::Small, body(12.0)),
        (TextStyle::Body, body(13.5)),
        (TextStyle::Button, body(13.5)),
        (TextStyle::Heading, bold(18.0)),
        (TextStyle::Monospace, FontId::monospace(13.0)),
    ]
    .into();

    let s = &mut style.spacing;
    s.item_spacing = vec2(8.0, 8.0);
    s.button_padding = vec2(10.0, 5.0);
    s.interact_size = vec2(32.0, 28.0);
    s.combo_height = 260.0;
    s.window_margin = Margin::same(16);
    s.menu_margin = Margin::same(6);
    s.scroll = ScrollStyle::floating();
    s.scroll.floating_width = 6.0;

    style.interaction.selectable_labels = false;
    style.interaction.tooltip_delay = 0.35;
    style.animation_time = 0.14;

    let mut v = Visuals::light();
    v.panel_fill = p.bg;
    v.window_fill = p.surface;
    v.window_stroke = Stroke::new(1.0_f32, p.border);
    v.window_corner_radius = CornerRadius::same(12);
    v.window_shadow = Shadow {
        offset: [0, 12],
        blur: 36,
        spread: 0,
        color: p.shadow_strong,
    };
    v.popup_shadow = Shadow {
        offset: [0, 6],
        blur: 18,
        spread: 0,
        color: p.shadow_strong,
    };
    v.menu_corner_radius = CornerRadius::same(10);
    v.extreme_bg_color = p.input;
    v.faint_bg_color = p.subtle;
    v.code_bg_color = p.subtle;
    v.hyperlink_color = p.accent;
    v.warn_fg_color = p.warning;
    v.error_fg_color = p.danger;
    v.selection.bg_fill = p.accent.gamma_multiply(0.18);
    v.selection.stroke = Stroke::new(1.5_f32, p.accent);
    v.text_cursor.stroke = Stroke::new(1.5_f32, p.accent);
    v.striped = false;
    v.indent_has_left_vline = false;
    v.override_text_color = None;

    let radius = CornerRadius::same(8);
    let w = &mut v.widgets;
    w.noninteractive.bg_fill = p.surface;
    w.noninteractive.weak_bg_fill = p.surface;
    w.noninteractive.bg_stroke = Stroke::new(1.0_f32, p.separator);
    w.noninteractive.fg_stroke = Stroke::new(1.0_f32, p.text);
    w.noninteractive.corner_radius = radius;

    for (state, fill, stroke) in [
        (&mut w.inactive, p.input, p.border),
        (&mut w.hovered, p.surface, p.border_strong),
        (&mut w.active, p.surface, p.accent),
        (&mut w.open, p.hover, p.border_strong),
    ] {
        state.bg_fill = fill;
        state.weak_bg_fill = fill;
        state.bg_stroke = Stroke::new(1.0_f32, stroke);
        state.fg_stroke = Stroke::new(1.2_f32, p.text);
        state.corner_radius = radius;
        state.expansion = 0.0;
    }

    style.visuals = v;
}

// ---- Cards & Containers ----

pub fn card_frame() -> Frame {
    Frame::new()
        .fill(PAL.surface)
        .stroke(Stroke::new(1.0_f32, PAL.border))
        .corner_radius(CornerRadius::same(10))
        .inner_margin(Margin::same(14))
        .shadow(Shadow {
            offset: [0, 1],
            blur: 3,
            spread: 0,
            color: PAL.shadow,
        })
}

pub fn card<R>(ui: &mut Ui, add_contents: impl FnOnce(&mut Ui) -> R) -> R {
    card_frame()
        .show(ui, |ui| {
            ui.set_width(ui.available_width());
            add_contents(ui)
        })
        .inner
}

pub fn card_sized<R>(
    ui: &mut Ui,
    height: f32,
    margin: Margin,
    add_contents: impl FnOnce(&mut Ui) -> R,
) -> R {
    let inner_h = (height - (margin.top as f32 + margin.bottom as f32)).max(40.0);
    card_frame()
        .inner_margin(margin)
        .show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.set_min_height(inner_h);
            ui.set_max_height(inner_h);
            add_contents(ui)
        })
        .inner
}

pub fn hairline(ui: &mut Ui) {
    let (rect, _) = ui.allocate_exact_size(vec2(ui.available_width(), 1.0), Sense::hover());
    ui.painter().hline(
        rect.x_range(),
        rect.center().y,
        Stroke::new(1.0_f32, PAL.border),
    );
}

pub fn truncated_galley(
    ui: &Ui,
    text: &str,
    font: FontId,
    color: Color32,
    max_width: f32,
) -> Arc<Galley> {
    let mut job = LayoutJob::single_section(text.to_owned(), TextFormat::simple(font, color));
    job.wrap = egui::text::TextWrapping::truncate_at_width(max_width.max(1.0));
    ui.fonts(|f| f.layout_job(job))
}

pub fn focus_ring(ui: &Ui, response: &Response, rect: Rect, radius: f32) {
    if response.has_focus() {
        ui.painter().rect_stroke(
            rect.expand(1.5),
            radius + 1.5,
            Stroke::new(2.0_f32, PAL.accent.gamma_multiply(0.65)),
            StrokeKind::Outside,
        );
    }
}

// ---- Buttons ----

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum ButtonStyle {
    Primary,
    PrimaryCta,
    Soft,
    Outline,
    DangerSoft,
    Quiet,
}

fn styled_button(
    ui: &mut Ui,
    text: &str,
    kind: ButtonStyle,
    enabled: bool,
    min_width: f32,
    height_override: Option<f32>,
) -> Response {
    let active_enabled = enabled && ui.is_enabled();
    let (font, pad_x, default_h, radius) = match kind {
        ButtonStyle::PrimaryCta => (bold(14.0), 22.0, 36.0, 9u8),
        ButtonStyle::Primary | ButtonStyle::Soft | ButtonStyle::DangerSoft => {
            (bold(13.0), 13.0, 31.0, 8u8)
        }
        ButtonStyle::Outline => (body(13.0), 11.0, 30.0, 8u8),
        ButtonStyle::Quiet => (body(13.0), 9.0, 28.0, 7u8),
    };
    let height = height_override.unwrap_or(default_h);
    let galley = ui.fonts(|f| f.layout_no_wrap(text.to_owned(), font, Color32::PLACEHOLDER));
    let width = (galley.size().x + pad_x * 2.0).max(min_width);
    let sense = if active_enabled {
        Sense::click()
    } else {
        Sense::hover()
    };
    let (rect, response) = ui.allocate_exact_size(vec2(width, height), sense);
    response.widget_info(|| WidgetInfo::labeled(WidgetType::Button, active_enabled, text));

    if ui.is_rect_visible(rect) {
        let hovered = response.hovered() && active_enabled;
        let pressed = response.is_pointer_button_down_on() && active_enabled;
        let (fill, stroke, fg) = match (kind, active_enabled) {
            (ButtonStyle::Primary | ButtonStyle::PrimaryCta, true) => (
                if pressed {
                    PAL.accent_pressed
                } else if hovered {
                    PAL.accent_hover
                } else {
                    PAL.accent
                },
                Stroke::NONE,
                PAL.on_accent,
            ),
            (ButtonStyle::Primary | ButtonStyle::PrimaryCta, false) => {
                (rgb(0xBF, 0xDB, 0xFE), Stroke::NONE, PAL.on_accent)
            }
            (ButtonStyle::Soft, true) => (
                if pressed {
                    rgb(0xBF, 0xDB, 0xFE)
                } else if hovered {
                    PAL.accent_soft_hover
                } else {
                    PAL.accent_soft
                },
                Stroke::new(1.0_f32, rgb(0xBF, 0xDB, 0xFE)),
                PAL.accent,
            ),
            (ButtonStyle::Soft, false) => (PAL.subtle, Stroke::NONE, PAL.faint),
            (ButtonStyle::Outline, true) => (
                if pressed {
                    PAL.pressed
                } else if hovered {
                    PAL.hover
                } else {
                    PAL.surface
                },
                Stroke::new(
                    1.0_f32,
                    if hovered {
                        PAL.border_strong
                    } else {
                        PAL.border
                    },
                ),
                PAL.text_2,
            ),
            (ButtonStyle::Outline, false) => {
                (PAL.input, Stroke::new(1.0_f32, PAL.border), PAL.faint)
            }
            (ButtonStyle::DangerSoft, true) => (
                if pressed || hovered {
                    PAL.danger_soft_hover
                } else {
                    PAL.danger_soft
                },
                Stroke::new(1.0_f32, rgb(0xFE, 0xCA, 0xCA)),
                PAL.danger,
            ),
            (ButtonStyle::DangerSoft, false) => (PAL.subtle, Stroke::NONE, PAL.faint),
            (ButtonStyle::Quiet, true) => (
                if pressed {
                    PAL.pressed
                } else if hovered {
                    PAL.hover
                } else {
                    Color32::TRANSPARENT
                },
                Stroke::NONE,
                if hovered { PAL.text } else { PAL.muted },
            ),
            (ButtonStyle::Quiet, false) => (Color32::TRANSPARENT, Stroke::NONE, PAL.faint),
        };

        ui.painter()
            .rect(rect, radius, fill, stroke, StrokeKind::Inside);
        let text_pos = pos2(
            rect.center().x - galley.size().x / 2.0,
            rect.center().y - galley.size().y / 2.0,
        );
        ui.painter().galley(text_pos, galley, fg);
        focus_ring(ui, &response, rect, f32::from(radius));
    }

    if active_enabled {
        response.on_hover_cursor(CursorIcon::PointingHand)
    } else {
        response
    }
}

pub fn primary_button(ui: &mut Ui, text: &str, enabled: bool) -> Response {
    styled_button(ui, text, ButtonStyle::Primary, enabled, 76.0, None)
}

pub fn primary_cta_button(ui: &mut Ui, text: &str, enabled: bool) -> Response {
    styled_button(ui, text, ButtonStyle::PrimaryCta, enabled, 118.0, None)
}

pub fn soft_button(ui: &mut Ui, text: &str, enabled: bool) -> Response {
    styled_button(ui, text, ButtonStyle::Soft, enabled, 68.0, None)
}

pub fn outline_button(ui: &mut Ui, text: &str, enabled: bool) -> Response {
    styled_button(ui, text, ButtonStyle::Outline, enabled, 52.0, None)
}

pub fn compact_outline_button(ui: &mut Ui, text: &str, enabled: bool) -> Response {
    styled_button(ui, text, ButtonStyle::Outline, enabled, 44.0, Some(27.0))
}

pub fn danger_soft_button(ui: &mut Ui, text: &str, enabled: bool) -> Response {
    styled_button(ui, text, ButtonStyle::DangerSoft, enabled, 82.0, Some(34.0))
}

pub fn quiet_button(ui: &mut Ui, text: &str, enabled: bool) -> Response {
    styled_button(ui, text, ButtonStyle::Quiet, enabled, 0.0, Some(26.0))
}

pub fn chip_button(ui: &mut Ui, text: &str) -> Response {
    let enabled = ui.is_enabled();
    let g = ui.fonts(|f| f.layout_no_wrap(text.to_owned(), body(11.5), Color32::PLACEHOLDER));
    let size = vec2(g.size().x + 12.0, 22.0);
    let sense = if enabled {
        Sense::click()
    } else {
        Sense::hover()
    };
    let (rect, response) = ui.allocate_exact_size(size, sense);
    if ui.is_rect_visible(rect) {
        let hovered = response.hovered() && enabled;
        let fill = if hovered { PAL.accent_soft } else { PAL.subtle };
        let stroke = Stroke::new(
            1.0_f32,
            if hovered {
                rgb(0xBF, 0xDB, 0xFE)
            } else {
                PAL.border
            },
        );
        let fg = if !enabled {
            PAL.faint
        } else if hovered {
            PAL.accent
        } else {
            PAL.text_2
        };
        ui.painter().rect(rect, 6, fill, stroke, StrokeKind::Inside);
        ui.painter().galley(
            pos2(
                rect.center().x - g.size().x / 2.0,
                rect.center().y - g.size().y / 2.0,
            ),
            g,
            fg,
        );
    }
    if enabled {
        response.on_hover_cursor(CursorIcon::PointingHand)
    } else {
        response
    }
}

// ---- Badges & Legends ----

pub fn badge_pill(ui: &mut Ui, text: &str, fg: Color32, bg: Color32) -> Response {
    let g = ui.fonts(|f| f.layout_no_wrap(text.to_owned(), body(12.0), fg));
    let size = vec2(g.size().x + 14.0, 22.0);
    let (rect, response) = ui.allocate_exact_size(size, Sense::hover());
    if ui.is_rect_visible(rect) {
        ui.painter().rect_filled(rect, 11, bg);
        ui.painter().galley(
            pos2(
                rect.center().x - g.size().x / 2.0,
                rect.center().y - g.size().y / 2.0,
            ),
            g,
            fg,
        );
    }
    response
}

pub fn badge_pill_truncated(
    ui: &mut Ui,
    text: &str,
    fg: Color32,
    bg: Color32,
    max_width: f32,
) -> Response {
    let g = truncated_galley(ui, text, body(12.0), fg, (max_width - 14.0).max(20.0));
    let size = vec2((g.size().x + 14.0).min(max_width), 22.0);
    let (rect, response) = ui.allocate_exact_size(size, Sense::hover());
    if ui.is_rect_visible(rect) {
        ui.painter().rect_filled(rect, 11, bg);
        ui.painter().galley(
            pos2(rect.left() + 7.0, rect.center().y - g.size().y / 2.0),
            g,
            fg,
        );
    }
    response
}

pub fn legend_pill(
    ui: &mut Ui,
    label: &str,
    dot_color: Color32,
    bg: Color32,
    fg: Color32,
) -> Response {
    let g = ui.fonts(|f| f.layout_no_wrap(label.to_owned(), body(11.5), fg));
    let size = vec2(g.size().x + 22.0, 21.0);
    let (rect, response) = ui.allocate_exact_size(size, Sense::hover());
    if ui.is_rect_visible(rect) {
        ui.painter().rect_filled(rect, 10, bg);
        ui.painter()
            .circle_filled(pos2(rect.left() + 9.0, rect.center().y), 3.5, dot_color);
        ui.painter().galley(
            pos2(rect.left() + 16.0, rect.center().y - g.size().y / 2.0),
            g,
            fg,
        );
    }
    response
}

// ---- Segmented Control ----

/// Smooth animated two-option segmented pill toggle. Returns `true` if `right_selected` changed.
pub fn segmented_toggle(
    ui: &mut Ui,
    id: &str,
    right_selected: &mut bool,
    left_label: &str,
    right_label: &str,
) -> bool {
    let enabled = ui.is_enabled();
    let width = ui.available_width();
    let height = 32.0;
    let (rect, _) = ui.allocate_exact_size(vec2(width, height), Sense::hover());
    let painter = ui.painter().clone();
    painter.rect_filled(rect, 9, PAL.subtle);

    let inner = rect.shrink(2.5);
    let half_w = inner.width() / 2.0;
    let current = if *right_selected { 1.0_f32 } else { 0.0_f32 };
    let anim = ui
        .ctx()
        .animate_value_with_time(Id::new((id, "seg")), current, 0.14);

    let pill = Rect::from_min_size(
        pos2(inner.left() + anim * half_w, inner.top()),
        vec2(half_w, inner.height()),
    );
    painter.add(
        Shadow {
            offset: [0, 1],
            blur: 3,
            spread: 0,
            color: Color32::from_black_alpha(18),
        }
        .as_shape(pill, 7),
    );
    painter.rect(
        pill,
        7,
        PAL.raised,
        Stroke::new(0.5_f32, PAL.border),
        StrokeKind::Inside,
    );

    let mut changed = false;
    for (idx, label) in [(0usize, left_label), (1usize, right_label)] {
        let seg_rect = Rect::from_min_size(
            pos2(inner.left() + half_w * idx as f32, inner.top()),
            vec2(half_w, inner.height()),
        );
        let sense = if enabled {
            Sense::click()
        } else {
            Sense::hover()
        };
        let resp = ui.interact(seg_rect, Id::new((id, idx)), sense);
        let selected = (*right_selected && idx == 1) || (!*right_selected && idx == 0);
        resp.widget_info(|| {
            WidgetInfo::selected(WidgetType::SelectableLabel, enabled, selected, label)
        });
        if enabled && resp.clicked() && !selected {
            *right_selected = idx == 1;
            changed = true;
        }
        let color = if !enabled {
            PAL.faint
        } else if selected {
            PAL.accent
        } else if resp.hovered() {
            PAL.text
        } else {
            PAL.muted
        };
        let font = if selected { bold(13.0) } else { body(13.0) };
        let g = ui.fonts(|f| f.layout_no_wrap(label.to_owned(), font, color));
        painter.galley(
            pos2(
                seg_rect.center().x - g.size().x / 2.0,
                seg_rect.center().y - g.size().y / 2.0,
            ),
            g,
            color,
        );
        if enabled {
            resp.on_hover_cursor(CursorIcon::PointingHand);
        }
    }
    changed
}

// ---- Numeric Stepper Field ----

/// Compact labeled integer field with integrated `−` / `+` stepper buttons.
pub fn stepper_field(
    ui: &mut Ui,
    id: &str,
    label: &str,
    value: &mut String,
    min: i32,
    tooltip: &str,
) -> bool {
    let mut changed = false;
    let enabled = ui.is_enabled();
    ui.vertical(|ui| {
        ui.spacing_mut().item_spacing.y = 4.0;
        let lbl = ui.add(
            egui::Label::new(RichText::new(label).font(body(12.5)).color(PAL.text_2))
                .selectable(false),
        );
        lbl.on_hover_text(tooltip);

        let total_w = ui.available_width();
        let btn_w = 26.0;
        let edit_w = (total_w - btn_w * 2.0 - 4.0).max(38.0);
        ui.horizontal(|ui| {
            ui.spacing_mut().item_spacing.x = 2.0;
            let parsed = value.trim().parse::<i32>().unwrap_or(min);
            let can_dec = enabled && parsed > min;
            if step_btn(ui, Id::new((id, "dec")), "−", btn_w, can_dec)
                .on_hover_text(tooltip)
                .clicked()
            {
                *value = (parsed - 1).max(min).to_string();
                changed = true;
            }
            let edit = ui.add_sized(
                vec2(edit_w, 28.0),
                egui::TextEdit::singleline(value)
                    .horizontal_align(egui::Align::Center)
                    .font(body(13.0)),
            );
            if edit.changed() {
                changed = true;
            }
            edit.on_hover_text(tooltip);

            let can_inc = enabled && parsed < 1_048_576;
            if step_btn(ui, Id::new((id, "inc")), "+", btn_w, can_inc)
                .on_hover_text(tooltip)
                .clicked()
            {
                *value = (parsed + 1).clamp(min, 1_048_576).to_string();
                changed = true;
            }
        });
    });
    changed
}

/// Inline compact stepper without label above (used alongside a label on the same row).
pub fn inline_stepper(ui: &mut Ui, id: &str, value: &mut String, min: i32, tooltip: &str) -> bool {
    let mut changed = false;
    let enabled = ui.is_enabled();
    let parsed = value.trim().parse::<i32>().unwrap_or(min);
    ui.horizontal(|ui| {
        ui.spacing_mut().item_spacing.x = 2.0;
        let can_dec = enabled && parsed > min;
        if step_btn(ui, Id::new((id, "dec")), "−", 26.0, can_dec)
            .on_hover_text(tooltip)
            .clicked()
        {
            *value = (parsed - 1).max(min).to_string();
            changed = true;
        }
        let edit = ui.add_sized(
            vec2(48.0, 28.0),
            egui::TextEdit::singleline(value)
                .horizontal_align(egui::Align::Center)
                .font(body(13.0)),
        );
        if edit.changed() {
            changed = true;
        }
        edit.on_hover_text(tooltip);
        let can_inc = enabled && parsed < 1_048_576;
        if step_btn(ui, Id::new((id, "inc")), "+", 26.0, can_inc)
            .on_hover_text(tooltip)
            .clicked()
        {
            *value = (parsed + 1).clamp(min, 1_048_576).to_string();
            changed = true;
        }
    });
    changed
}

fn step_btn(ui: &mut Ui, id: Id, glyph: &str, width: f32, enabled: bool) -> Response {
    let sense = if enabled {
        Sense::click()
    } else {
        Sense::hover()
    };
    let (rect, response) = ui.allocate_exact_size(vec2(width, 28.0), sense);
    let _ = id;
    if ui.is_rect_visible(rect) {
        let hovered = response.hovered() && enabled;
        let pressed = response.is_pointer_button_down_on() && enabled;
        let fill = if !enabled {
            PAL.input
        } else if pressed {
            PAL.pressed
        } else if hovered {
            PAL.hover
        } else {
            PAL.surface
        };
        let fg = if enabled { PAL.text_2 } else { PAL.faint };
        ui.painter().rect(
            rect,
            7,
            fill,
            Stroke::new(
                1.0_f32,
                if hovered {
                    PAL.border_strong
                } else {
                    PAL.border
                },
            ),
            StrokeKind::Inside,
        );
        ui.painter()
            .text(rect.center(), Align2::CENTER_CENTER, glyph, bold(14.0), fg);
    }
    if enabled {
        response.on_hover_cursor(CursorIcon::PointingHand)
    } else {
        response
    }
}

// ---- Custom Checkbox Glyph ----

pub fn paint_checkbox(
    painter: &egui::Painter,
    center: Pos2,
    checked: bool,
    mixed: bool,
    hovered: bool,
    enabled: bool,
) {
    let bx = Rect::from_center_size(center, vec2(16.0, 16.0));
    if checked || mixed {
        let fill = if enabled {
            if hovered {
                PAL.accent_hover
            } else {
                PAL.accent
            }
        } else {
            rgb(0x93, 0xC5, 0xFD)
        };
        painter.rect_filled(bx, 4, fill);
        let stroke = Stroke::new(1.8_f32, Color32::WHITE);
        if mixed && !checked {
            painter.line_segment(
                [
                    pos2(bx.left() + 4.0, bx.center().y),
                    pos2(bx.right() - 4.0, bx.center().y),
                ],
                stroke,
            );
        } else {
            let p1 = pos2(bx.left() + 3.5, bx.center().y + 0.2);
            let p2 = pos2(bx.left() + 6.6, bx.bottom() - 4.0);
            let p3 = pos2(bx.right() - 3.3, bx.top() + 4.2);
            painter.line_segment([p1, p2], stroke);
            painter.line_segment([p2, p3], stroke);
        }
    } else {
        let border = if !enabled {
            PAL.border
        } else if hovered {
            PAL.accent
        } else {
            PAL.border_strong
        };
        painter.rect(
            bx,
            4,
            PAL.surface,
            Stroke::new(1.3_f32, border),
            StrokeKind::Inside,
        );
    }
}

// ---- Progress Bar ----

pub fn progress_bar(ui: &mut Ui, fraction: f32, width: f32) {
    let (rect, _) = ui.allocate_exact_size(vec2(width, 6.0), Sense::hover());
    let radius = CornerRadius::same(3);
    ui.painter().rect_filled(rect, radius, PAL.border);
    let clamped = fraction.clamp(0.0, 1.0);
    if clamped > 0.0 {
        let mut fill = rect;
        fill.set_width((rect.width() * clamped).max(6.0));
        ui.painter().rect_filled(fill, radius, PAL.accent);
    }
}

// ---- Vector Spreadsheet App Logo & Taskbar Icon ----

pub fn spreadsheet_logo(ui: &mut Ui, size: f32) -> Response {
    let (rect, response) = ui.allocate_exact_size(vec2(size, size), Sense::hover());
    if ui.is_rect_visible(rect) {
        paint_spreadsheet_logo(ui.painter(), rect);
    }
    response
}

pub fn paint_spreadsheet_logo(painter: &egui::Painter, rect: Rect) {
    let s = rect.width().min(rect.height());
    let r = (s * 0.24).round();
    painter.rect_filled(rect, CornerRadius::same(r as u8), PAL.accent);

    let sheet = Rect::from_min_max(
        pos2(rect.left() + s * 0.20, rect.top() + s * 0.23),
        pos2(rect.left() + s * 0.80, rect.top() + s * 0.77),
    );
    let sheet_r = (s * 0.08).max(2.0);
    painter.rect_filled(sheet, CornerRadius::same(sheet_r as u8), Color32::WHITE);

    let head_h = sheet.height() * 0.30;
    let head = Rect::from_min_size(sheet.min, vec2(sheet.width(), head_h));
    painter.rect_filled(
        head,
        CornerRadius {
            nw: sheet_r as u8,
            ne: sheet_r as u8,
            sw: 0,
            se: 0,
        },
        rgb(0xBF, 0xDB, 0xFE),
    );

    let lw = (s * 0.055).max(1.2);
    let grid_stroke = Stroke::new(lw, PAL.accent);
    let y1 = sheet.top() + head_h;
    let y2 = sheet.top() + sheet.height() * 0.56;
    let y3 = sheet.top() + sheet.height() * 0.78;
    painter.hline(sheet.x_range(), y1, grid_stroke);
    painter.hline(sheet.x_range(), y2, grid_stroke);
    painter.hline(sheet.x_range(), y3, grid_stroke);
    let vx = sheet.left() + sheet.width() * 0.42;
    painter.vline(vx, sheet.y_range(), grid_stroke);
}

/// Renders an anti-aliased RGBA icon matching [`paint_spreadsheet_logo`] for the OS window/taskbar.
pub fn app_icon_rgba(size: u32) -> Vec<u8> {
    let mut out = vec![0u8; (size * size * 4) as usize];
    let s = size as f32;
    let radius = s * 0.24;
    let samples = 4;
    let inv = 1.0 / (samples * samples) as f32;

    let sample_color = |x: f32, y: f32| -> [f32; 4] {
        // Signed distance to rounded square [0, s] x [0, s]
        let cx = x - s * 0.5;
        let cy = y - s * 0.5;
        let hx = s * 0.5 - radius;
        let hy = s * 0.5 - radius;
        let dx = cx.abs() - hx;
        let dy = cy.abs() - hy;
        let outside = (dx.max(0.0).powi(2) + dy.max(0.0).powi(2)).sqrt() + dx.max(dy).min(0.0);
        if outside > radius {
            return [0.0, 0.0, 0.0, 0.0];
        }
        let u = x / s;
        let v = y / s;
        let in_sheet = (0.20..=0.80).contains(&u) && (0.23..=0.77).contains(&v);
        if !in_sheet {
            return [37.0, 99.0, 235.0, 255.0]; // #2563EB
        }
        let lw = 0.045;
        let on_h = (v - 0.39).abs() < lw * 0.5
            || (v - 0.53).abs() < lw * 0.5
            || (v - 0.65).abs() < lw * 0.5;
        let on_v = (u - 0.45).abs() < lw * 0.5;
        if on_h || on_v {
            return [37.0, 99.0, 235.0, 255.0];
        }
        if v < 0.39 {
            return [191.0, 219.0, 254.0, 255.0]; // #BFDBFE
        }
        [255.0, 255.0, 255.0, 255.0]
    };

    for py in 0..size {
        for px in 0..size {
            let mut acc = [0.0_f32; 4];
            for sy in 0..samples {
                for sx in 0..samples {
                    let x = px as f32 + (sx as f32 + 0.5) / samples as f32;
                    let y = py as f32 + (sy as f32 + 0.5) / samples as f32;
                    let c = sample_color(x, y);
                    for i in 0..4 {
                        acc[i] += c[i];
                    }
                }
            }
            let idx = ((py * size + px) * 4) as usize;
            out[idx] = (acc[0] * inv).round().clamp(0.0, 255.0) as u8;
            out[idx + 1] = (acc[1] * inv).round().clamp(0.0, 255.0) as u8;
            out[idx + 2] = (acc[2] * inv).round().clamp(0.0, 255.0) as u8;
            out[idx + 3] = (acc[3] * inv).round().clamp(0.0, 255.0) as u8;
        }
    }
    out
}

// ---- Modal Dialog with Dimmed Backdrop ----

#[derive(Clone, Copy)]
pub enum ModalTone {
    Info,
    Success,
    Warning,
    Danger,
}

/// Renders a dimmed backdrop + centered elevated white dialog card.
/// Returns `true` if the user clicked the dimmed backdrop outside the dialog.
pub fn modal_dialog(
    ctx: &egui::Context,
    id: &str,
    title: &str,
    tone: ModalTone,
    width: f32,
    body_fn: impl FnOnce(&mut Ui),
    footer_fn: impl FnOnce(&mut Ui),
) -> bool {
    let screen = ctx.screen_rect();
    let mut backdrop_clicked = false;
    egui::Area::new(Id::new((id, "backdrop")))
        .order(Order::Foreground)
        .fixed_pos(screen.min)
        .show(ctx, |ui| {
            let resp = ui.allocate_response(screen.size(), Sense::click());
            ui.painter().rect_filled(screen, 0, PAL.backdrop);
            if resp.clicked() {
                backdrop_clicked = true;
            }
        });

    egui::Area::new(Id::new((id, "card")))
        .order(Order::Foreground)
        .anchor(Align2::CENTER_CENTER, vec2(0.0, -8.0))
        .show(ctx, |ui| {
            Frame::new()
                .fill(PAL.surface)
                .stroke(Stroke::new(1.0_f32, PAL.border))
                .corner_radius(CornerRadius::same(14))
                .inner_margin(Margin::same(20))
                .shadow(Shadow {
                    offset: [0, 16],
                    blur: 44,
                    spread: 0,
                    color: PAL.shadow_strong,
                })
                .show(ui, |ui| {
                    ui.set_width(width.min((screen.width() - 48.0).max(300.0)));
                    ui.horizontal(|ui| {
                        let (dot_bg, dot_fg, glyph) = match tone {
                            ModalTone::Info => (PAL.accent_soft, PAL.accent, "i"),
                            ModalTone::Success => (PAL.success_soft, PAL.success, "✓"),
                            ModalTone::Warning => (PAL.warning_soft, PAL.warning, "!"),
                            ModalTone::Danger => (PAL.danger_soft, PAL.danger, "×"),
                        };
                        let (badge_rect, _) =
                            ui.allocate_exact_size(vec2(26.0, 26.0), Sense::hover());
                        ui.painter()
                            .circle_filled(badge_rect.center(), 13.0, dot_bg);
                        ui.painter().text(
                            badge_rect.center(),
                            Align2::CENTER_CENTER,
                            glyph,
                            bold(14.0),
                            dot_fg,
                        );
                        ui.add_space(4.0);
                        ui.label(RichText::new(title).font(bold(16.5)).color(PAL.text));
                    });
                    ui.add_space(10.0);
                    hairline(ui);
                    ui.add_space(12.0);
                    body_fn(ui);
                    ui.add_space(16.0);
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), footer_fn);
                });
        });

    backdrop_clicked
}
