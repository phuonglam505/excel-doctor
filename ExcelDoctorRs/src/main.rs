#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod core;

use std::collections::HashSet;
use std::fs;
use std::path::Path;
use std::rc::Rc;
use std::sync::{Arc, Mutex};
use std::thread;

use slint::{Color, ComponentHandle, Model, ModelRc, SharedString, VecModel};

use crate::core::analyzer::analyze_excel_file;
use crate::core::cleaner::clean_excel_file;
use crate::core::i18n::{build_diagnostics_text, category_label, get_pack, LangId};
use crate::core::models::{CleanOptions, FileAnalysis, SmartPreset};
use crate::core::ooxml_utils::{default_output_path, format_number, format_size, is_supported_excel_path};
use crate::core::tools::*;

slint::include_modules!();

struct AppState {
    lang: LangId,
    active_preset: SmartPreset,
    current_file: Option<String>,
    current_analysis: Option<FileAnalysis>,
    selected_sheets: Vec<(String, bool)>,
    last_output_path: Option<String>,
    last_tool_output: Option<String>,
    batch_files: Vec<String>,
}

impl Default for AppState {
    fn default() -> Self {
        Self {
            lang: LangId::load_saved(),
            active_preset: SmartPreset::Balanced,
            current_file: None,
            current_analysis: None,
            selected_sheets: Vec::new(),
            last_output_path: None,
            last_tool_output: None,
            batch_files: Vec::new(),
        }
    }
}

fn main() {
    #[cfg(windows)]
    unsafe {
        let app_id: Vec<u16> = "ExcelDoctor.Rust.5.0\0".encode_utf16().collect();
        let _ = windows_sys::Win32::UI::Shell::SetCurrentProcessExplicitAppUserModelID(app_id.as_ptr());
    }

    let args: Vec<String> = std::env::args().collect();
    if let Some(code) = try_handle_cli(&args) {
        std::process::exit(code);
    }

    let initial_file = args
        .iter()
        .skip(1)
        .find(|a| !a.starts_with("--") && Path::new(a).exists())
        .cloned();
    let initial_tab: i32 = args
        .iter()
        .skip(1)
        .find_map(|a| a.strip_prefix("--tab=").and_then(|v| v.parse::<i32>().ok()))
        .unwrap_or(0);

    let ui = AppWindow::new().expect("Failed to initialize Slint UI");
    let state = Arc::new(Mutex::new(AppState::default()));

    // Initialize language & balanced preset
    let init_lang = state.lock().unwrap().lang;
    ui.set_lang_index(init_lang as i32);
    apply_preset_to_ui(&ui, &state, SmartPreset::Balanced);
    apply_language_to_ui(&ui, &state, init_lang, false);
    if (0..=2).contains(&initial_tab) {
        ui.set_active_tab(initial_tab);
    }

    // 1. Language switcher
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_lang_changed(move |idx| {
            if let Some(u) = ui_weak.upgrade() {
                let lang = LangId::from_index(idx);
                apply_language_to_ui(&u, &st, lang, true);
            }
        });
    }

    // 2. Preset selector
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_preset_clicked(move |idx| {
            if let Some(u) = ui_weak.upgrade() {
                apply_preset_to_ui(&u, &st, SmartPreset::from_index(idx));
            }
        });
    }

    // 3. Custom option changed
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_custom_option_changed(move || {
            if let Some(u) = ui_weak.upgrade() {
                let lang = {
                    let mut g = st.lock().unwrap();
                    g.active_preset = SmartPreset::Custom;
                    g.lang
                };
                u.set_active_preset(SmartPreset::Custom as i32);
                u.set_t_preset_hint(get_pack(lang).hint_custom.into());
            }
        });
    }

    // 4. Sheet checkbox toggled
    {
        let st = Arc::clone(&state);
        let ui_weak = ui.as_weak();
        ui.on_sheet_toggled(move |idx, checked| {
            let mut g = st.lock().unwrap();
            if let Some(entry) = g.selected_sheets.get_mut(idx as usize) {
                entry.1 = checked;
            }
            drop(g);
            if let Some(u) = ui_weak.upgrade() {
                let rows = u.get_sheet_rows();
                if let Some(mut row) = rows.row_data(idx as usize) {
                    row.selected = checked;
                    rows.set_row_data(idx as usize, row);
                }
            }
        });
    }

    // 5. Pick single Excel file (shared between Tab 1 & Tab 3)
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_pick_file_clicked(move || {
            let lang = st.lock().unwrap().lang;
            let title = get_pack(lang).btn_pick_file;
            if let Some(path) = rfd::FileDialog::new()
                .set_title(title)
                .add_filter("Excel Files", &["xlsx", "xlsm", "xltx", "xltm"])
                .pick_file()
            {
                let p = path.to_string_lossy().to_string();
                load_and_analyze_async(ui_weak.clone(), Arc::clone(&st), p);
            }
        });
    }

    // 6. Apply Smart Recommendation
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_apply_recommended_clicked(move || {
            if let Some(u) = ui_weak.upgrade() {
                let rec = st
                    .lock()
                    .unwrap()
                    .current_analysis
                    .as_ref()
                    .map(|a| a.recommended_preset);
                if let Some(p) = rec {
                    apply_preset_to_ui(&u, &st, p);
                }
            }
        });
    }

    // 7. Run Single File Optimization
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_run_single_clicked(move || {
            let Some(u) = ui_weak.upgrade() else { return };
            let (input, opts, lang) = {
                let g = st.lock().unwrap();
                let Some(f) = g.current_file.clone() else { return };
                let mut o = read_options_from_ui(&u);
                if !g.selected_sheets.is_empty() {
                    let sel: HashSet<String> = g
                        .selected_sheets
                        .iter()
                        .filter(|(_, c)| *c)
                        .map(|(n, _)| n.clone())
                        .collect();
                    if sel.is_empty() {
                        u.set_status_text("Vui lòng chọn ít nhất 1 Sheet để xử lý!".into());
                        return;
                    }
                    if sel.len() < g.selected_sheets.len() {
                        o.selected_sheets = Some(sel);
                    }
                }
                (f, o, g.lang)
            };

            let out_path = default_output_path(&input, "_fixed");
            u.set_is_busy(true);
            u.set_has_output(false);
            u.set_single_progress(4.0);
            u.set_result_banner_text("".into());
            u.set_status_text(get_pack(lang).status_cleaning.into());

            let ui_w = ui_weak.clone();
            let st_c = Arc::clone(&st);
            thread::spawn(move || {
                let ui_prog = ui_w.clone();
                let res = clean_excel_file(&input, &out_path, &opts, move |pct, msg| {
                    let msg_owned = msg.to_string();
                    let _ = ui_prog.upgrade_in_event_loop(move |u| {
                        u.set_single_progress(pct);
                        u.set_status_text(msg_owned.into());
                    });
                });

                let _ = ui_w.upgrade_in_event_loop(move |u| {
                    u.set_is_busy(false);
                    if res.success {
                        st_c.lock().unwrap().last_output_path = Some(res.output_path.clone());
                        u.set_has_output(true);
                        u.set_single_progress(100.0);
                        let banner = format!(
                            "✓ {} → {} (giảm {:.1}% trong {:.2}s) — {}",
                            format_size(res.original_size_bytes),
                            format_size(res.new_size_bytes),
                            res.reduction_percent(),
                            res.elapsed_seconds,
                            Path::new(&res.output_path)
                                .file_name()
                                .and_then(|s| s.to_str())
                                .unwrap_or("")
                        );
                        u.set_result_banner_text(banner.into());
                        u.set_status_text(format!("Đã lưu: {}", res.output_path).into());
                        u.set_single_log_text(res.logs.join("\n").into());
                        u.set_active_sub_tab(2);
                    } else {
                        u.set_single_progress(0.0);
                        u.set_status_text(format!("Lỗi: {}", res.error_message).into());
                        u.set_single_log_text(format!("LỖI: {}", res.error_message).into());
                    }
                });
            });
        });
    }

    // 8. Open output file / folder
    {
        let st = Arc::clone(&state);
        ui.on_open_output_file_clicked(move || {
            if let Some(p) = st.lock().unwrap().last_output_path.clone() {
                shell_open(&p);
            }
        });
    }
    {
        let st = Arc::clone(&state);
        ui.on_open_output_folder_clicked(move || {
            if let Some(p) = st.lock().unwrap().last_output_path.clone() {
                shell_reveal_in_explorer(&p);
            }
        });
    }

    // 9. Batch handlers
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_batch_add_files_clicked(move || {
            if let Some(paths) = rfd::FileDialog::new()
                .add_filter("Excel Files", &["xlsx", "xlsm", "xltx", "xltm"])
                .pick_files()
            {
                let mut g = st.lock().unwrap();
                for p in paths {
                    let s = p.to_string_lossy().to_string();
                    if !g.batch_files.iter().any(|x| x.eq_ignore_ascii_case(&s)) {
                        g.batch_files.push(s);
                    }
                }
                drop(g);
                if let Some(u) = ui_weak.upgrade() {
                    refresh_batch_preview(&u, &st);
                }
            }
        });
    }
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_batch_add_folder_clicked(move || {
            if let Some(folder) = rfd::FileDialog::new().pick_folder() {
                if let Ok(entries) = fs::read_dir(&folder) {
                    let mut g = st.lock().unwrap();
                    for ent in entries.flatten() {
                        let p = ent.path();
                        if p.is_file() && is_supported_excel_path(&p) {
                            let s = p.to_string_lossy().to_string();
                            if !g.batch_files.iter().any(|x| x.eq_ignore_ascii_case(&s)) {
                                g.batch_files.push(s);
                            }
                        }
                    }
                }
                if let Some(u) = ui_weak.upgrade() {
                    refresh_batch_preview(&u, &st);
                }
            }
        });
    }
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_batch_clear_clicked(move || {
            st.lock().unwrap().batch_files.clear();
            if let Some(u) = ui_weak.upgrade() {
                u.set_batch_progress(0.0);
                refresh_batch_preview(&u, &st);
            }
        });
    }
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_batch_run_clicked(move || {
            let Some(u) = ui_weak.upgrade() else { return };
            let (files, preset) = {
                let g = st.lock().unwrap();
                (g.batch_files.clone(), g.active_preset)
            };
            if files.is_empty() {
                return;
            }
            let opts = if preset == SmartPreset::Custom {
                read_options_from_ui(&u)
            } else {
                CleanOptions::from_preset(preset)
            };
            u.set_is_busy(true);
            u.set_batch_progress(2.0);
            u.set_batch_log_text(format!("Bắt đầu xử lý hàng loạt {} file...\n", files.len()).into());

            let ui_w = ui_weak.clone();
            thread::spawn(move || {
                let mut total_orig = 0u64;
                let mut total_new = 0u64;
                let mut ok_cnt = 0usize;
                let mut log = format!("Bắt đầu xử lý hàng loạt {} file...\n\n", files.len());
                let total = files.len();

                for (i, f) in files.iter().enumerate() {
                    let out = default_output_path(f, "_fixed");
                    let res = clean_excel_file(f, &out, &opts, |_, _| {});
                    let fname = Path::new(f).file_name().and_then(|s| s.to_str()).unwrap_or(f);
                    if res.success {
                        ok_cnt += 1;
                        total_orig += res.original_size_bytes;
                        total_new += res.new_size_bytes;
                        log.push_str(&format!(
                            "[{}/{}] ✓ {} : {} → {} (-{:.1}%, {:.2}s)\n",
                            i + 1,
                            total,
                            fname,
                            format_size(res.original_size_bytes),
                            format_size(res.new_size_bytes),
                            res.reduction_percent(),
                            res.elapsed_seconds
                        ));
                    } else {
                        log.push_str(&format!("[{}/{}] ✗ {} : {}\n", i + 1, total, fname, res.error_message));
                    }
                    let pct = ((i + 1) as f32 / total as f32) * 100.0;
                    let log_snap = log.clone();
                    let _ = ui_w.upgrade_in_event_loop(move |u| {
                        u.set_batch_progress(pct);
                        u.set_batch_log_text(log_snap.into());
                    });
                }

                let saved = total_orig.saturating_sub(total_new);
                let pct = if total_orig > 0 {
                    (saved as f64 / total_orig as f64) * 100.0
                } else {
                    0.0
                };
                log.push_str(&format!(
                    "\n=== HOÀN TẤT: {}/{} thành công | Tổng tiết kiệm: {} ({:.1}%) ===\n",
                    ok_cnt,
                    total,
                    format_size(saved),
                    pct
                ));
                let _ = ui_w.upgrade_in_event_loop(move |u| {
                    u.set_is_busy(false);
                    u.set_batch_progress(100.0);
                    u.set_batch_log_text(log.into());
                });
            });
        });
    }

    // 10. 6 Excel Utilities
    {
        let ui_weak = ui.as_weak();
        let st = Arc::clone(&state);
        ui.on_run_tool_clicked(move |tool_idx| {
            let Some(u) = ui_weak.upgrade() else { return };
            let cur_file = st.lock().unwrap().current_file.clone();

            if tool_idx == 5 {
                // Merge workbooks: include current file (if any) + user-picked files
                let mut merge_list: Vec<String> = Vec::new();
                if let Some(cf) = cur_file {
                    merge_list.push(cf);
                }
                if let Some(more) = rfd::FileDialog::new()
                    .set_title("Chọn các file Excel cần gộp")
                    .add_filter("Excel Files", &["xlsx", "xlsm"])
                    .pick_files()
                {
                    for p in more {
                        let s = p.to_string_lossy().to_string();
                        if !merge_list.iter().any(|x| x.eq_ignore_ascii_case(&s)) {
                            merge_list.push(s);
                        }
                    }
                }
                if merge_list.len() < 2 {
                    u.set_tool_log_text("Cần ít nhất 2 file Excel để gộp thành 1 Workbook!".into());
                    return;
                }
                let out_path = default_output_path(&merge_list[0], "_merged");
                run_tool_background(ui_weak.clone(), Arc::clone(&st), "Đang gộp các Workbook...", move || {
                    merge_workbooks(&merge_list, &out_path)
                });
                return;
            }

            let Some(input) = cur_file else {
                u.set_tool_log_text("Vui lòng chọn 1 file Excel ở thanh trên cùng trước!".into());
                return;
            };

            let p = Path::new(&input);
            let dir = p.parent().unwrap_or_else(|| Path::new("."));
            let stem = p.file_stem().and_then(|s| s.to_str()).unwrap_or("excel");

            match tool_idx {
                0 => {
                    let out_dir = dir.join(format!("{}_sheets", stem)).to_string_lossy().to_string();
                    run_tool_background(ui_weak.clone(), Arc::clone(&st), "Đang tách từng Sheet thành file .xlsx...", move || {
                        split_workbook_by_sheets(&input, &out_dir)
                    });
                }
                1 => {
                    let out_dir = dir.join(format!("{}_media", stem)).to_string_lossy().to_string();
                    run_tool_background(ui_weak.clone(), Arc::clone(&st), "Đang trích xuất hình ảnh & file nhúng OLE...", move || {
                        extract_media_and_embeddings(&input, &out_dir)
                    });
                }
                2 => {
                    let out = default_output_path(&input, "_unhidden");
                    run_tool_background(ui_weak.clone(), Arc::clone(&st), "Đang hiện toàn bộ Sheet ẩn (hidden / veryHidden)...", move || {
                        unhide_all_sheets(&input, &out)
                    });
                }
                3 => {
                    let out = default_output_path(&input, "_values");
                    run_tool_background(ui_weak.clone(), Arc::clone(&st), "Đang chuyển toàn bộ Công thức → Giá trị tĩnh...", move || {
                        convert_formulas_to_values(&input, &out)
                    });
                }
                4 => {
                    let out = default_output_path(&input, "_no_links");
                    run_tool_background(ui_weak.clone(), Arc::clone(&st), "Đang xóa toàn bộ Hyperlinks...", move || {
                        remove_all_hyperlinks(&input, &out)
                    });
                }
                _ => {}
            }
        });
    }

    {
        let st = Arc::clone(&state);
        ui.on_tool_open_output_clicked(move || {
            if let Some(p) = st.lock().unwrap().last_tool_output.clone() {
                if Path::new(&p).is_dir() {
                    shell_open(&p);
                } else {
                    shell_reveal_in_explorer(&p);
                }
            }
        });
    }

    // If an initial Excel file was passed on CLI, analyze it automatically on startup
    if let Some(init_f) = initial_file {
        load_and_analyze_async(ui.as_weak(), Arc::clone(&state), init_f);
    }

    // Open full-screen maximized (supports restore/minimize/resize freely)
    let ui_max = ui.as_weak();
    let _ = slint::invoke_from_event_loop(move || {
        if let Some(u) = ui_max.upgrade() {
            u.window().set_maximized(true);
        }
    });
    let _ = ui.run();
}

fn load_and_analyze_async(ui_weak: slint::Weak<AppWindow>, state: Arc<Mutex<AppState>>, path: String) {
    if let Some(u) = ui_weak.upgrade() {
        let lang = state.lock().unwrap().lang;
        u.set_is_busy(true);
        u.set_file_path_display(path.clone().into());
        u.set_status_text(get_pack(lang).status_analyzing.into());
        u.set_single_progress(25.0);
        u.set_result_banner_text("".into());
    }

    thread::spawn(move || {
        let res = analyze_excel_file(&path);
        let _ = ui_weak.upgrade_in_event_loop(move |u| {
            u.set_is_busy(false);
            match res {
                Ok(analysis) => {
                    let (lang, rec_preset) = {
                        let mut g = state.lock().unwrap();
                        g.current_file = Some(path.clone());
                        g.selected_sheets = analysis
                            .sheets
                            .iter()
                            .map(|s| (s.name.clone(), true))
                            .collect();
                        let rec = analysis.recommended_preset;
                        g.current_analysis = Some(analysis.clone());
                        (g.lang, rec)
                    };

                    u.set_has_file(true);
                    u.set_has_output(false);
                    u.set_single_progress(0.0);
                    u.set_recommended_preset(rec_preset as i32);
                    apply_preset_to_ui(&u, &state, rec_preset);
                    render_analysis_to_ui(&u, lang, &analysis);
                    update_tool_file_banner(&u, lang, Some(&path), Some(&analysis));
                    u.set_status_text(
                        format!(
                            "Phân tích xong! ({} sheets, {})",
                            analysis.sheets.len(),
                            format_size(analysis.file_size_bytes)
                        )
                        .into(),
                    );
                    u.set_tool_log_text(
                        format!(
                            "Đã sẵn sàng file: {} ({}, {} sheets).\nBấm trực tiếp các tiện ích ở phía trên để chạy ngay!",
                            analysis.file_name,
                            format_size(analysis.file_size_bytes),
                            analysis.sheets.len()
                        )
                        .into(),
                    );
                }
                Err(err) => {
                    u.set_single_progress(0.0);
                    u.set_status_text(format!("Lỗi: {}", err).into());
                    u.set_diagnostics_text(format!("KHÔNG THỂ PHÂN TÍCH FILE:\n{}", err).into());
                }
            }
        });
    });
}

fn render_analysis_to_ui(u: &AppWindow, lang: LangId, a: &FileAnalysis) {
    u.set_kpi_size_val(format_size(a.file_size_bytes).into());
    u.set_kpi_images_val(format!("{} ({})", a.images.len(), format_size(a.media_bytes)).into());
    u.set_kpi_objects_val(
        format!(
            "{} / {}",
            format_number(a.total_shapes),
            format_number(a.total_phantom_shapes)
        )
        .into(),
    );
    u.set_kpi_bloat_val(
        format!(
            "{} / {} xf",
            format_number(a.total_excess_cells),
            format_number(a.cell_xfs_count)
        )
        .into(),
    );

    let bd_rows: Vec<BreakdownRow> = a
        .breakdown
        .iter()
        .map(|b| BreakdownRow {
            label: category_label(lang, &b.category_key).into(),
            size_text: format!("{} ({:.1}%)", format_size(b.size_bytes), b.pct).into(),
            ratio: (b.pct / 100.0) as f32,
            bar_color: parse_hex_color(&b.color_hex),
        })
        .collect();
    u.set_breakdown_rows(ModelRc::from(Rc::new(VecModel::from(bd_rows))));

    let sh_rows: Vec<SheetRow> = a
        .sheets
        .iter()
        .map(|s| {
            let badge = match s.hidden_state.as_str() {
                "veryHidden" => "veryHidden".to_string(),
                "hidden" => "hidden".to_string(),
                _ => String::new(),
            };
            let info = format!(
                "{} • Dữ liệu: {}×{} • Ghost: {} • Shapes: {}",
                format_size(s.xml_size_bytes),
                s.data_rows,
                s.data_cols,
                format_number(s.excess_blank_cells),
                s.shapes_count
            );
            SheetRow {
                name: s.name.clone().into(),
                info: info.into(),
                hidden_badge: badge.into(),
                selected: true,
            }
        })
        .collect();
    u.set_sheet_rows(ModelRc::from(Rc::new(VecModel::from(sh_rows))));
    u.set_diagnostics_text(build_diagnostics_text(lang, a).into());
}

fn run_tool_background<F>(
    ui_weak: slint::Weak<AppWindow>,
    state: Arc<Mutex<AppState>>,
    busy_msg: &str,
    job: F,
) where
    F: FnOnce() -> crate::core::models::ToolResult + Send + 'static,
{
    if let Some(u) = ui_weak.upgrade() {
        u.set_is_busy(true);
        u.set_has_tool_output(false);
        u.set_tool_log_text(busy_msg.into());
    }
    thread::spawn(move || {
        let res = job();
        let _ = ui_weak.upgrade_in_event_loop(move |u| {
            u.set_is_busy(false);
            if res.success {
                state.lock().unwrap().last_tool_output = Some(res.output_path.clone());
                u.set_has_tool_output(!res.output_path.is_empty());
                let mut text = format!("✓ {}\nĐầu ra: {}\n", res.summary, res.output_path);
                if !res.logs.is_empty() {
                    text.push('\n');
                    text.push_str(&res.logs.join("\n"));
                }
                u.set_tool_log_text(text.into());
            } else {
                u.set_tool_log_text(format!("✗ LỖI: {}", res.error_message).into());
            }
        });
    });
}

fn apply_preset_to_ui(u: &AppWindow, state: &Arc<Mutex<AppState>>, preset: SmartPreset) {
    let lang = {
        let mut g = state.lock().unwrap();
        g.active_preset = preset;
        g.lang
    };
    let o = CleanOptions::from_preset(preset);
    u.set_active_preset(preset as i32);
    u.set_opt_compress_images(o.compress_images);
    u.set_opt_jpeg_quality(o.image_jpeg_quality as f32);
    u.set_opt_max_dim_idx(match o.image_max_dimension {
        800 => 0,
        1024 => 1,
        1280 => 2,
        1600 => 3,
        2048 => 4,
        _ => 5,
    });
    u.set_opt_convert_png(o.convert_opaque_png_to_jpeg);
    u.set_opt_rm_phantom(o.remove_phantom_objects);
    u.set_opt_rm_shapes(o.remove_all_shapes);
    u.set_opt_rm_drawings(o.remove_all_drawings);
    u.set_opt_rm_controls(o.remove_form_and_activex);
    u.set_opt_rm_ole(o.remove_ole_embeddings);
    u.set_opt_trim_cells(o.trim_excess_cells);
    u.set_opt_clean_styles(o.clean_unused_styles);
    u.set_opt_clean_strings(o.clean_shared_strings);
    u.set_opt_clean_names(o.clean_broken_names);
    u.set_opt_clean_printer(o.clean_printer_settings);
    u.set_opt_clean_calc(o.clean_calc_chain);
    u.set_opt_clean_cxml(o.clean_custom_xml);
    u.set_opt_rm_comments(o.remove_comments);

    let p = get_pack(lang);
    let hint = match preset {
        SmartPreset::Safe => p.hint_safe,
        SmartPreset::Balanced => p.hint_bal,
        SmartPreset::MaxShrink => p.hint_max,
        SmartPreset::DataOnly => p.hint_data,
        SmartPreset::Custom => p.hint_custom,
    };
    u.set_t_preset_hint(hint.into());
}

fn read_options_from_ui(u: &AppWindow) -> CleanOptions {
    let dim = match u.get_opt_max_dim_idx() {
        0 => 800,
        1 => 1024,
        2 => 1280,
        3 => 1600,
        4 => 2048,
        _ => 0,
    };
    CleanOptions {
        compress_images: u.get_opt_compress_images(),
        image_max_dimension: dim,
        image_jpeg_quality: u.get_opt_jpeg_quality().round().clamp(40.0, 95.0) as u8,
        convert_opaque_png_to_jpeg: u.get_opt_convert_png(),
        remove_phantom_objects: u.get_opt_rm_phantom(),
        remove_all_shapes: u.get_opt_rm_shapes(),
        remove_all_drawings: u.get_opt_rm_drawings(),
        remove_form_and_activex: u.get_opt_rm_controls(),
        remove_ole_embeddings: u.get_opt_rm_ole(),
        trim_excess_cells: u.get_opt_trim_cells(),
        clean_unused_styles: u.get_opt_clean_styles(),
        clean_shared_strings: u.get_opt_clean_strings(),
        clean_broken_names: u.get_opt_clean_names(),
        clean_printer_settings: u.get_opt_clean_printer(),
        clean_calc_chain: u.get_opt_clean_calc(),
        clean_custom_xml: u.get_opt_clean_cxml(),
        remove_comments: u.get_opt_rm_comments(),
        selected_sheets: None,
    }
}

fn apply_language_to_ui(u: &AppWindow, state: &Arc<Mutex<AppState>>, lang: LangId, persist: bool) {
    if persist {
        lang.save();
    }
    let (cur_file, cur_analysis, active_preset, has_batch) = {
        let mut g = state.lock().unwrap();
        g.lang = lang;
        (
            g.current_file.clone(),
            g.current_analysis.clone(),
            g.active_preset,
            !g.batch_files.is_empty(),
        )
    };

    let l = get_pack(lang);
    u.set_t_win_title(l.win_title.into());
    u.set_t_hdr_title(l.hdr_title.into());
    u.set_t_hdr_sub(l.hdr_sub.into());
    u.set_t_footer(l.footer.into());
    u.set_t_tab_single(l.tab_single.into());
    u.set_t_tab_batch(l.tab_batch.into());
    u.set_t_tab_tools(l.tab_tools.into());
    u.set_t_btn_pick(l.btn_pick_file.into());
    u.set_t_btn_autorec(l.btn_auto_rec.into());
    if cur_file.is_none() {
        u.set_file_path_display(l.placeholder_no_file.into());
        u.set_status_text(l.status_ready.into());
        u.set_diagnostics_text(l.diag_empty.into());
        u.set_single_log_text(l.log_empty.into());
        u.set_tool_log_text(l.tools_guide.into());
    }
    u.set_t_kpi_size(l.kpi_size.into());
    u.set_t_kpi_images(l.kpi_images.into());
    u.set_t_kpi_objects(l.kpi_objects.into());
    u.set_t_kpi_bloat(l.kpi_bloat.into());
    u.set_t_breakdown_title(l.breakdown_title.into());
    u.set_t_breakdown_empty(l.breakdown_empty.into());
    u.set_t_sub_diag(l.sub_diag.into());
    u.set_t_sub_sheets(l.sub_sheets.into());
    u.set_t_sub_log(l.sub_log.into());
    u.set_t_right_title(l.right_title.into());
    u.set_t_preset_safe(l.preset_safe.into());
    u.set_t_preset_bal(l.preset_bal.into());
    u.set_t_preset_max(l.preset_max.into());
    u.set_t_preset_data(l.preset_data.into());
    u.set_t_preset_hint(
        match active_preset {
            SmartPreset::Safe => l.hint_safe,
            SmartPreset::Balanced => l.hint_bal,
            SmartPreset::MaxShrink => l.hint_max,
            SmartPreset::DataOnly => l.hint_data,
            SmartPreset::Custom => l.hint_custom,
        }
        .into(),
    );

    let dims: Vec<SharedString> = vec![
        "800".into(),
        "1024".into(),
        "1280".into(),
        "1600".into(),
        "2048".into(),
        l.dim_keep_orig.into(),
    ];
    u.set_dim_choices(ModelRc::from(Rc::new(VecModel::from(dims))));

    u.set_t_sec1(l.sec1_images.into());
    u.set_t_chk_img(l.chk_compress_img.into());
    u.set_t_lbl_dim(l.lbl_max_dim.into());
    u.set_t_lbl_qual_prefix(l.lbl_quality_prefix.into());
    u.set_t_chk_png(l.chk_convert_png.into());
    u.set_t_sec2(l.sec2_objects.into());
    u.set_t_chk_phantom(l.chk_rm_phantom.into());
    u.set_t_chk_shapes(l.chk_rm_shapes.into());
    u.set_t_chk_drawings(l.chk_rm_drawings.into());
    u.set_t_chk_controls(l.chk_rm_controls.into());
    u.set_t_chk_ole(l.chk_rm_ole.into());
    u.set_t_sec3(l.sec3_bloat.into());
    u.set_t_chk_trim(l.chk_trim_cells.into());
    u.set_t_chk_styles(l.chk_clean_styles.into());
    u.set_t_chk_strings(l.chk_clean_strings.into());
    u.set_t_sec4(l.sec4_junk.into());
    u.set_t_chk_names(l.chk_clean_names.into());
    u.set_t_chk_printer(l.chk_clean_printer.into());
    u.set_t_chk_calc(l.chk_clean_calc.into());
    u.set_t_chk_cxml(l.chk_clean_cxml.into());
    u.set_t_chk_comments(l.chk_rm_comments.into());
    u.set_t_btn_run(l.btn_run_single.into());
    u.set_t_btn_open_file(l.btn_open_file.into());
    u.set_t_btn_open_folder(l.btn_open_folder.into());
    u.set_t_batch_files(l.btn_batch_files.into());
    u.set_t_batch_folder(l.btn_batch_folder.into());
    u.set_t_batch_clear(l.btn_batch_clear.into());
    u.set_t_batch_run(l.btn_batch_run.into());
    u.set_t_batch_preset(l.batch_preset_lbl.into());
    if !has_batch {
        u.set_batch_log_text(l.batch_empty.into());
    }
    u.set_t_tools_log_hdr(l.tools_log_hdr.into());
    u.set_t_tool_open_out(l.btn_tool_open_out.into());

    u.set_t_tool_title_0(l.tool_titles[0].into());
    u.set_t_tool_desc_0(l.tool_descs[0].into());
    u.set_t_tool_btn_0(l.tool_btns[0].into());
    u.set_t_tool_title_1(l.tool_titles[1].into());
    u.set_t_tool_desc_1(l.tool_descs[1].into());
    u.set_t_tool_btn_1(l.tool_btns[1].into());
    u.set_t_tool_title_2(l.tool_titles[2].into());
    u.set_t_tool_desc_2(l.tool_descs[2].into());
    u.set_t_tool_btn_2(l.tool_btns[2].into());
    u.set_t_tool_title_3(l.tool_titles[3].into());
    u.set_t_tool_desc_3(l.tool_descs[3].into());
    u.set_t_tool_btn_3(l.tool_btns[3].into());
    u.set_t_tool_title_4(l.tool_titles[4].into());
    u.set_t_tool_desc_4(l.tool_descs[4].into());
    u.set_t_tool_btn_4(l.tool_btns[4].into());
    u.set_t_tool_title_5(l.tool_titles[5].into());
    u.set_t_tool_desc_5(l.tool_descs[5].into());
    u.set_t_tool_btn_5(l.tool_btns[5].into());

    update_tool_file_banner(u, lang, cur_file.as_deref(), cur_analysis.as_ref());
    if let Some(a) = cur_analysis.as_ref() {
        render_analysis_to_ui(u, lang, a);
    }
}

fn update_tool_file_banner(
    u: &AppWindow,
    lang: LangId,
    cur_file: Option<&str>,
    analysis: Option<&FileAnalysis>,
) {
    let l = get_pack(lang);
    if let Some(f) = cur_file {
        let fname = Path::new(f).file_name().and_then(|s| s.to_str()).unwrap_or(f);
        let mut s = format!("{}{}", l.tools_ready_prefix, fname);
        if let Some(a) = analysis {
            s.push_str(&format!("  ({} • {} sheets)", format_size(a.file_size_bytes), a.sheets.len()));
        }
        s.push_str(l.tools_ready_suffix);
        u.set_tool_file_status(s.into());
    } else {
        u.set_tool_file_status(l.tools_pick_hint.into());
    }
}

fn refresh_batch_preview(u: &AppWindow, state: &Arc<Mutex<AppState>>) {
    let g = state.lock().unwrap();
    if g.batch_files.is_empty() {
        u.set_has_batch_files(false);
        u.set_batch_log_text(get_pack(g.lang).batch_empty.into());
    } else {
        u.set_has_batch_files(true);
        let mut s = format!("Đã chọn {} file Excel:\n\n", g.batch_files.len());
        for (i, f) in g.batch_files.iter().enumerate() {
            let sz = fs::metadata(f).map(|m| m.len()).unwrap_or(0);
            s.push_str(&format!("  {}. {} ({})\n", i + 1, f, format_size(sz)));
        }
        u.set_batch_log_text(s.into());
    }
}

fn parse_hex_color(hex: &str) -> Color {
    let h = hex.trim_start_matches('#');
    if h.len() == 6 {
        let r = u8::from_str_radix(&h[0..2], 16).unwrap_or(37);
        let g = u8::from_str_radix(&h[2..4], 16).unwrap_or(99);
        let b = u8::from_str_radix(&h[4..6], 16).unwrap_or(235);
        Color::from_rgb_u8(r, g, b)
    } else {
        Color::from_rgb_u8(37, 99, 235)
    }
}

fn shell_open(path: &str) {
    #[cfg(windows)]
    unsafe {
        let op: Vec<u16> = "open\0".encode_utf16().collect();
        let target: Vec<u16> = format!("{}\0", path).encode_utf16().collect();
        windows_sys::Win32::UI::Shell::ShellExecuteW(
            std::ptr::null_mut(),
            op.as_ptr(),
            target.as_ptr(),
            std::ptr::null(),
            std::ptr::null(),
            windows_sys::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL,
        );
    }
}

fn shell_reveal_in_explorer(file_path: &str) {
    #[cfg(windows)]
    unsafe {
        let op: Vec<u16> = "open\0".encode_utf16().collect();
        let exe: Vec<u16> = "explorer.exe\0".encode_utf16().collect();
        let params: Vec<u16> = format!("/select,\"{}\"\0", file_path).encode_utf16().collect();
        windows_sys::Win32::UI::Shell::ShellExecuteW(
            std::ptr::null_mut(),
            op.as_ptr(),
            exe.as_ptr(),
            params.as_ptr(),
            std::ptr::null(),
            windows_sys::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL,
        );
    }
}

fn try_handle_cli(args: &[String]) -> Option<i32> {
    if args.len() < 3 {
        return None;
    }
    let cmd = args[1].to_ascii_lowercase();
    match cmd.as_str() {
        "--cli-clean" => {
            let input = &args[2];
            let output = if args.len() >= 4 && !args[3].starts_with("--") {
                args[3].clone()
            } else {
                default_output_path(input, "_fixed")
            };
            let flags: HashSet<String> = args.iter().map(|s| s.to_ascii_lowercase()).collect();
            let mut opts = if flags.contains("--max") {
                CleanOptions::from_preset(SmartPreset::MaxShrink)
            } else if flags.contains("--safe") {
                CleanOptions::from_preset(SmartPreset::Safe)
            } else if flags.contains("--dataonly") {
                CleanOptions::from_preset(SmartPreset::DataOnly)
            } else {
                CleanOptions::from_preset(SmartPreset::Balanced)
            };
            if flags.contains("--remove-ole") {
                opts.remove_ole_embeddings = true;
            }
            let res = clean_excel_file(input, &output, &opts, |_, _| {});
            let _ = fs::write(
                format!("{}.log.txt", output),
                format!(
                    "SUCCESS={}\nORIG={}\nNEW={}\nPCT={:.2}\nTIME={:.3}\nERR={}\n{}",
                    res.success,
                    res.original_size_bytes,
                    res.new_size_bytes,
                    res.reduction_percent(),
                    res.elapsed_seconds,
                    res.error_message,
                    res.logs.join("\n")
                ),
            );
            Some(if res.success { 0 } else { 1 })
        }
        "--cli-split" if args.len() >= 4 => {
            Some(if split_workbook_by_sheets(&args[2], &args[3]).success { 0 } else { 1 })
        }
        "--cli-extract" if args.len() >= 4 => {
            Some(if extract_media_and_embeddings(&args[2], &args[3]).success { 0 } else { 1 })
        }
        "--cli-unhide" if args.len() >= 4 => {
            Some(if unhide_all_sheets(&args[2], &args[3]).success { 0 } else { 1 })
        }
        "--cli-values" if args.len() >= 4 => {
            Some(if convert_formulas_to_values(&args[2], &args[3]).success { 0 } else { 1 })
        }
        "--cli-nohl" if args.len() >= 4 => {
            Some(if remove_all_hyperlinks(&args[2], &args[3]).success { 0 } else { 1 })
        }
        "--cli-merge" if args.len() >= 5 => {
            let out = &args[2];
            let inputs: Vec<String> = args[3..].to_vec();
            Some(if merge_workbooks(&inputs, out).success { 0 } else { 1 })
        }
        _ => None,
    }
}
