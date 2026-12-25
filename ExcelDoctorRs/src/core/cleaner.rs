use std::collections::{HashMap, HashSet};
use std::fs::{self, File};
use std::io::{BufWriter, Write};
use std::path::Path;
use std::time::Instant;

use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};
use rayon::prelude::*;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

use crate::core::image_compressor::compress_image;
use crate::core::models::{CleanOptions, CleanResult};
use crate::core::ooxml_utils::*;

pub fn clean_excel_file<F>(
    input_path: &str,
    output_path: &str,
    opts: &CleanOptions,
    mut on_progress: F,
) -> CleanResult
where
    F: FnMut(f32, &str),
{
    let t0 = Instant::now();
    let mut logs: Vec<String> = Vec::new();
    let fail = |msg: String, orig: u64, logs: Vec<String>| CleanResult {
        success: false,
        error_message: msg,
        input_path: input_path.to_string(),
        output_path: output_path.to_string(),
        original_size_bytes: orig,
        new_size_bytes: 0,
        elapsed_seconds: t0.elapsed().as_secs_f64(),
        logs,
    };

    on_progress(5.0, "Đang đọc file Excel vào bộ nhớ...");
    let raw_bytes = match fs::read(input_path) {
        Ok(b) => b,
        Err(e) => return fail(format!("Không thể đọc file: {}", e), 0, logs),
    };
    let original_size = raw_bytes.len() as u64;
    let file_name = Path::new(input_path)
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("workbook.xlsx");
    logs.push(format!("Bắt đầu tối ưu hóa: {} ({})", file_name, format_size(original_size)));

    let (mut order, mut entries) = match read_zip_to_map(&raw_bytes) {
        Ok(v) => v,
        Err(e) => return fail(e, original_size, logs),
    };
    drop(raw_bytes);

    // Map workbook sheets
    let wb_rels = entries
        .get("xl/_rels/workbook.xml.rels")
        .map(|b| parse_rels(b))
        .unwrap_or_default();
    let rel_map: HashMap<String, String> = wb_rels
        .iter()
        .map(|r| (r.id.clone(), resolve_rel_target("xl/workbook.xml", &r.target)))
        .collect();
    let all_sheets = entries
        .get("xl/workbook.xml")
        .map(|b| parse_workbook_sheets(b, &rel_map))
        .unwrap_or_default();

    let target_sheet_paths: HashSet<String> = all_sheets
        .iter()
        .filter(|(name, _)| {
            opts.selected_sheets
                .as_ref()
                .map(|sel| sel.contains(name))
                .unwrap_or(true)
        })
        .map(|(_, path)| path.clone())
        .collect();

    logs.push(format!(
        "Phạm vi xử lý: {}/{} sheet.",
        target_sheet_paths.len(),
        all_sheets.len()
    ));

    // 1. Drawings / Shapes / Phantom Objects
    on_progress(15.0, "Đang xử lý Drawings / Shapes / Phantom Objects...");
    let mut removed_shapes_total = 0usize;
    let mut removed_drawings_count = 0usize;

    if opts.remove_all_drawings {
        for sp in &target_sheet_paths {
            let rp = rels_path_for(sp);
            let s_rels = entries.get(&rp).map(|b| parse_rels(b)).unwrap_or_default();
            let mut draw_rids = HashSet::new();
            for r in &s_rels {
                if r.rel_type.to_ascii_lowercase().ends_with("/drawing") {
                    draw_rids.insert(r.id.clone());
                    let target = resolve_rel_target(sp, &r.target);
                    if entries.remove(&target).is_some() {
                        removed_drawings_count += 1;
                    }
                    entries.remove(&rels_path_for(&target));
                }
            }
            if !draw_rids.is_empty() {
                if let Some(ws) = entries.get(sp).cloned() {
                    let cleaned = strip_elements_from_xml(&ws, &["drawing"]);
                    entries.insert(sp.clone(), cleaned);
                }
            }
        }
        if removed_drawings_count > 0 {
            logs.push(format!(
                "• Đã xóa toàn bộ {} Drawings & hình ảnh đính kèm trong các sheet được chọn.",
                removed_drawings_count
            ));
        }
    } else if opts.remove_all_shapes || opts.remove_phantom_objects {
        let mut drawing_paths: HashSet<String> = HashSet::new();
        for sp in &target_sheet_paths {
            let rp = rels_path_for(sp);
            if let Some(rb) = entries.get(&rp) {
                for r in parse_rels(rb) {
                    if r.rel_type.to_ascii_lowercase().ends_with("/drawing") {
                        drawing_paths.insert(resolve_rel_target(sp, &r.target));
                    }
                }
            }
        }
        for dp in drawing_paths {
            if let Some(d_bytes) = entries.get(&dp).cloned() {
                let (new_xml, removed) = filter_drawing_anchors(&d_bytes, opts.remove_all_shapes);
                if removed > 0 {
                    removed_shapes_total += removed;
                    entries.insert(dp, new_xml);
                }
            }
        }
        if removed_shapes_total > 0 {
            if opts.remove_all_shapes {
                logs.push(format!(
                    "• Đã xóa {} Shapes/Objects (giữ nguyên hình ảnh & biểu đồ).",
                    format_number(removed_shapes_total)
                ));
            } else {
                logs.push(format!(
                    "• Đã xóa {} Phantom Objects (ẩn / kích thước 0x0).",
                    format_number(removed_shapes_total)
                ));
            }
        }
    }

    // 2. Form Controls / ActiveX Controls (keep Comment VML)
    if opts.remove_form_and_activex {
        let mut ctrl_removed = 0usize;
        let keys: Vec<String> = entries.keys().cloned().collect();
        for k in keys {
            let low = k.to_ascii_lowercase();
            if low.starts_with("xl/activex/") || low.starts_with("xl/ctrlprops/") {
                entries.remove(&k);
                ctrl_removed += 1;
            }
        }
        for sp in &target_sheet_paths {
            if let Some(ws) = entries.get(sp).cloned() {
                let cleaned = strip_elements_from_xml(&ws, &["controls"]);
                if cleaned.len() != ws.len() {
                    entries.insert(sp.clone(), cleaned);
                    ctrl_removed += 1;
                }
            }
            let rp = rels_path_for(sp);
            let s_rels = entries.get(&rp).map(|b| parse_rels(b)).unwrap_or_default();
            for r in &s_rels {
                if r.rel_type.to_ascii_lowercase().ends_with("/vmldrawing") {
                    let vml_path = resolve_rel_target(sp, &r.target);
                    if let Some(vml) = entries.get(&vml_path).cloned() {
                        let (filtered, rm_cnt, has_remaining) = filter_vml_shapes(&vml, true, false);
                        if rm_cnt > 0 {
                            ctrl_removed += rm_cnt;
                            if has_remaining {
                                entries.insert(vml_path, filtered);
                            } else {
                                entries.remove(&vml_path);
                                if let Some(ws) = entries.get(sp).cloned() {
                                    entries.insert(sp.clone(), strip_elements_from_xml(&ws, &["legacyDrawing"]));
                                }
                            }
                        }
                    }
                }
            }
        }
        if ctrl_removed > 0 {
            logs.push(format!("• Đã xóa {} Form Controls / ActiveX Controls.", ctrl_removed));
        }
    }

    // 3. OLE Embeddings
    if opts.remove_ole_embeddings {
        let mut ole_removed = 0usize;
        let keys: Vec<String> = entries.keys().cloned().collect();
        for k in keys {
            if k.to_ascii_lowercase().starts_with("xl/embeddings/") {
                entries.remove(&k);
                ole_removed += 1;
            }
        }
        for sp in &target_sheet_paths {
            if let Some(ws) = entries.get(sp).cloned() {
                let cleaned = strip_elements_from_xml(&ws, &["oleObjects"]);
                if cleaned.len() != ws.len() {
                    entries.insert(sp.clone(), cleaned);
                }
            }
        }
        if ole_removed > 0 {
            logs.push(format!("• Đã xóa {} đối tượng nhúng OLE (xl/embeddings).", ole_removed));
        }
    }

    // 4. Comments
    if opts.remove_comments {
        let mut cmt_removed = 0usize;
        for sp in &target_sheet_paths {
            let rp = rels_path_for(sp);
            let s_rels = entries.get(&rp).map(|b| parse_rels(b)).unwrap_or_default();
            for r in &s_rels {
                let rt = r.rel_type.to_ascii_lowercase();
                if rt.ends_with("/comments") || rt.contains("threadedcomments") {
                    let target = resolve_rel_target(sp, &r.target);
                    if entries.remove(&target).is_some() {
                        cmt_removed += 1;
                    }
                } else if rt.ends_with("/vmldrawing") {
                    let vml_path = resolve_rel_target(sp, &r.target);
                    if let Some(vml) = entries.get(&vml_path).cloned() {
                        let (filtered, rm_cnt, has_remaining) = filter_vml_shapes(&vml, false, true);
                        if rm_cnt > 0 {
                            if has_remaining {
                                entries.insert(vml_path, filtered);
                            } else {
                                entries.remove(&vml_path);
                                if let Some(ws) = entries.get(sp).cloned() {
                                    entries.insert(sp.clone(), strip_elements_from_xml(&ws, &["legacyDrawing"]));
                                }
                            }
                        }
                    }
                }
            }
        }
        if cmt_removed > 0 {
            logs.push(format!("• Đã xóa {} file Comments / Threaded Comments.", cmt_removed));
        }
    }

    // Remove unreferenced media if drawings were removed
    if opts.remove_all_drawings {
        prune_unreferenced_media(&mut entries);
    }

    // 5. Parallel Multi-Core Image Compression (Rayon)
    on_progress(32.0, "Đang nén hình ảnh đa luồng (xl/media)...");
    if opts.compress_images && !opts.remove_all_drawings {
        let media_keys: Vec<String> = entries
            .keys()
            .filter(|k| k.to_ascii_lowercase().starts_with("xl/media/"))
            .cloned()
            .collect();

        if !media_keys.is_empty() {
            let max_dim = opts.image_max_dimension;
            let quality = opts.image_jpeg_quality;
            let conv_png = opts.convert_opaque_png_to_jpeg;

            let work: Vec<(String, Vec<u8>)> = media_keys
                .iter()
                .filter_map(|k| entries.get(k).map(|d| (k.clone(), d.clone())))
                .collect();

            let results: Vec<(String, usize, crate::core::image_compressor::ImageCompressOutcome)> =
                work.into_par_iter()
                    .map(|(k, data)| {
                        let orig_len = data.len();
                        let ext = Path::new(&k)
                            .extension()
                            .and_then(|s| s.to_str())
                            .unwrap_or("");
                        let outcome = compress_image(&data, ext, max_dim, quality, conv_png);
                        (k, orig_len, outcome)
                    })
                    .collect();

            let mut compressed_cnt = 0usize;
            let mut converted_jpeg_cnt = 0usize;
            let mut saved_bytes = 0u64;
            let mut renamed_paths: HashMap<String, String> = HashMap::new();

            for (old_path, orig_len, outcome) in results {
                if !outcome.changed {
                    continue;
                }
                compressed_cnt += 1;
                saved_bytes += orig_len.saturating_sub(outcome.data.len()) as u64;
                if outcome.converted_to_jpeg {
                    converted_jpeg_cnt += 1;
                    let stem = match old_path.rfind('.') {
                        Some(dot) => &old_path[..dot],
                        None => &old_path,
                    };
                    let mut new_path = format!("{}.{}", stem, outcome.new_ext);
                    let mut n = 1;
                    while new_path != old_path && entries.contains_key(&new_path) {
                        new_path = format!("{}_{}.{}", stem, n, outcome.new_ext);
                        n += 1;
                    }
                    entries.remove(&old_path);
                    entries.insert(new_path.clone(), outcome.data);
                    if !order.contains(&new_path) {
                        order.push(new_path.clone());
                    }
                    renamed_paths.insert(old_path, new_path);
                } else {
                    entries.insert(old_path, outcome.data);
                }
            }

            if !renamed_paths.is_empty() {
                update_rels_for_renamed_media(&mut entries, &renamed_paths);
                ensure_content_type_default(&mut entries, "jpeg", "image/jpeg");
            }

            if compressed_cnt > 0 {
                let extra = if converted_jpeg_cnt > 0 {
                    format!(" (trong đó {} ảnh chuyển sang JPEG)", converted_jpeg_cnt)
                } else {
                    String::new()
                };
                logs.push(format!(
                    "• Đã nén {} hình ảnh (đa luồng), tiết kiệm {}{}.",
                    compressed_cnt,
                    format_size(saved_bytes),
                    extra
                ));
            }
        }
    }

    // 6. Trim Excess Blank Formatted Rows/Cells (Ghost cells & Dimension)
    on_progress(58.0, "Đang cắt gọn vùng định dạng thừa (Ghost cells)...");
    if opts.trim_excess_cells {
        let mut total_rows_trimmed = 0usize;
        let mut total_cells_trimmed = 0usize;
        for sp in &target_sheet_paths {
            if let Some(ws) = entries.get(sp).cloned() {
                let (trimmed_xml, r_rm, c_rm) = trim_worksheet_ghost_cells(&ws);
                if r_rm > 0 || c_rm > 0 {
                    total_rows_trimmed += r_rm;
                    total_cells_trimmed += c_rm;
                    entries.insert(sp.clone(), trimmed_xml);
                }
            }
        }
        if total_rows_trimmed > 0 || total_cells_trimmed > 0 {
            logs.push(format!(
                "• Đã cắt gọn vùng định dạng thừa: xóa {} dòng trống và {} ô trống dư thừa.",
                format_number(total_rows_trimmed),
                format_number(total_cells_trimmed)
            ));
        }
    }

    // 7. Deduplicate & Prune Unused Styles (styles.xml cellXfs)
    on_progress(70.0, "Đang tối ưu hóa styles.xml (cellXfs)...");
    if opts.clean_unused_styles {
        if let Some((old_xfs, new_xfs)) = clean_unused_styles(&mut entries, &all_sheets) {
            if new_xfs < old_xfs {
                logs.push(format!(
                    "• Đã tối ưu Styles: giảm từ {} xuống {} cellXfs.",
                    format_number(old_xfs),
                    format_number(new_xfs)
                ));
            }
        }
    }

    // 8. Prune Unreferenced SharedStrings
    on_progress(78.0, "Đang dọn dẹp sharedStrings.xml...");
    if opts.clean_shared_strings {
        if let Some((old_cnt, new_cnt)) = clean_shared_strings(&mut entries, &all_sheets) {
            if new_cnt < old_cnt {
                logs.push(format!(
                    "• Đã dọn SharedStrings: giảm từ {} xuống {} chuỗi.",
                    format_number(old_cnt),
                    format_number(new_cnt)
                ));
            }
        }
    }

    // 9. Broken Defined Names (#REF!)
    on_progress(84.0, "Đang dọn Defined Names, printerSettings, calcChain...");
    if opts.clean_broken_names {
        if let Some(wb) = entries.get("xl/workbook.xml").cloned() {
            let (new_wb, removed) = clean_broken_defined_names(&wb);
            if removed > 0 {
                entries.insert("xl/workbook.xml".to_string(), new_wb);
                logs.push(format!("• Đã xóa {} Defined Names lỗi (#REF!).", removed));
            }
        }
    }

    // 10. PrinterSettings (safely strip r:id from <pageSetup>)
    if opts.clean_printer_settings {
        let mut pr_removed = 0usize;
        let keys: Vec<String> = entries.keys().cloned().collect();
        for k in keys {
            if k.to_ascii_lowercase().starts_with("xl/printersettings/") {
                entries.remove(&k);
                pr_removed += 1;
            }
        }
        if pr_removed > 0 {
            for (_, sp) in &all_sheets {
                if let Some(ws) = entries.get(sp).cloned() {
                    let cleaned = strip_pagesetup_rid(&ws);
                    entries.insert(sp.clone(), cleaned);
                }
            }
            logs.push(format!(
                "• Đã xóa {} file cấu hình máy in thừa (printerSettings).",
                pr_removed
            ));
        }
    }

    // 11. calcChain.xml
    if opts.clean_calc_chain {
        if entries.remove("xl/calcChain.xml").is_some() {
            logs.push("• Đã dọn dẹp calcChain.xml (Excel sẽ tự tái tạo sạch khi mở).".to_string());
        }
    }

    // 12. CustomXML
    if opts.clean_custom_xml {
        let mut cx_removed = 0usize;
        let keys: Vec<String> = entries.keys().cloned().collect();
        for k in keys {
            if k.to_ascii_lowercase().starts_with("customxml/") {
                entries.remove(&k);
                cx_removed += 1;
            }
        }
        if cx_removed > 0 {
            logs.push(format!("• Đã xóa {} thành phần CustomXML ẩn.", cx_removed));
        }
    }

    // 13. Sync all .rels and [Content_Types].xml to guarantee 100% OOXML package integrity
    on_progress(90.0, "Đang đồng bộ liên kết .rels & [Content_Types].xml...");
    sync_rels_and_content_types(&mut entries);

    // 14. Write output ZIP atomically with fast Deflate level 6
    on_progress(94.0, "Đang đóng gói file Excel đầu ra...");
    if let Err(e) = write_zip_from_map(output_path, &order, &entries) {
        return fail(e, original_size, logs);
    }

    let new_size = fs::metadata(output_path).map(|m| m.len()).unwrap_or(0);
    let elapsed = t0.elapsed().as_secs_f64();
    let pct = if original_size > 0 {
        (1.0 - (new_size as f64 / original_size as f64)) * 100.0
    } else {
        0.0
    };
    logs.push(format!(
        "Hoàn tất trong {:.2}s! Dung lượng: {} → {} (giảm {:.1}%).",
        elapsed,
        format_size(original_size),
        format_size(new_size),
        pct
    ));
    on_progress(100.0, "Hoàn tất!");

    CleanResult {
        success: true,
        error_message: String::new(),
        input_path: input_path.to_string(),
        output_path: output_path.to_string(),
        original_size_bytes: original_size,
        new_size_bytes: new_size,
        elapsed_seconds: elapsed,
        logs,
    }
}

pub fn write_zip_from_map(
    output_path: &str,
    order: &[String],
    entries: &HashMap<String, Vec<u8>>,
) -> Result<(), String> {
    if let Some(parent) = Path::new(output_path).parent() {
        if !parent.as_os_str().is_empty() {
            let _ = fs::create_dir_all(parent);
        }
    }
    let file = File::create(output_path)
        .map_err(|e| format!("Không thể tạo file đầu ra '{}': {}", output_path, e))?;
    let mut zip = ZipWriter::new(BufWriter::new(file));

    let mut written: HashSet<&str> = HashSet::with_capacity(entries.len());
    let mut write_one = |name: &str, data: &[u8]| -> Result<(), String> {
        let low = name.to_ascii_lowercase();
        let is_precompressed = low.ends_with(".jpg")
            || low.ends_with(".jpeg")
            || low.ends_with(".png")
            || low.ends_with(".gif")
            || low.ends_with(".webp");
        let options = if is_precompressed {
            SimpleFileOptions::default().compression_method(CompressionMethod::Stored)
        } else {
            SimpleFileOptions::default()
                .compression_method(CompressionMethod::Deflated)
                .compression_level(Some(6))
        };
        zip.start_file(name, options)
            .map_err(|e| format!("Lỗi ghi mục ZIP '{}': {}", name, e))?;
        zip.write_all(data)
            .map_err(|e| format!("Lỗi ghi dữ liệu '{}': {}", name, e))?;
        Ok(())
    };

    for name in order {
        if let Some(data) = entries.get(name) {
            write_one(name, data)?;
            written.insert(name.as_str());
        }
    }
    let mut extras: Vec<&String> = entries
        .keys()
        .filter(|k| !written.contains(k.as_str()))
        .collect();
    extras.sort();
    for name in extras {
        if let Some(data) = entries.get(name) {
            write_one(name, data)?;
        }
    }

    zip.finish()
        .map_err(|e| format!("Lỗi hoàn tất file ZIP: {}", e))?;
    Ok(())
}

pub fn parse_workbook_sheets(
    xml: &[u8],
    rel_map: &HashMap<String, String>,
) -> Vec<(String, String)> {
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut out = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                if local_name(e.name().into_inner()) == b"sheet" {
                    let mut name = String::new();
                    let mut rid = String::new();
                    for attr in e.attributes().flatten() {
                        match local_name(attr.key.as_ref()) {
                            b"name" => name = attr.unescape_value().unwrap_or_default().to_string(),
                            b"id" => rid = attr.unescape_value().unwrap_or_default().to_string(),
                            _ => {}
                        }
                    }
                    if let Some(target) = rel_map.get(&rid) {
                        out.push((name, target.clone()));
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    out
}

pub fn strip_elements_from_xml(xml: &[u8], tag_names: &[&str]) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);
    let mut skip_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                if skip_depth > 0 {
                    skip_depth += 1;
                } else {
                    let ln = local_name(e.name().into_inner());
                    if tag_names.iter().any(|t| t.as_bytes() == ln) {
                        skip_depth = 1;
                    } else {
                        let _ = writer.write_event(Event::Start(e));
                    }
                }
            }
            Ok(Event::Empty(e)) => {
                if skip_depth == 0 {
                    let ln = local_name(e.name().into_inner());
                    if !tag_names.iter().any(|t| t.as_bytes() == ln) {
                        let _ = writer.write_event(Event::Empty(e));
                    }
                }
            }
            Ok(Event::End(e)) => {
                if skip_depth > 0 {
                    skip_depth -= 1;
                } else {
                    let _ = writer.write_event(Event::End(e));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                if skip_depth == 0 {
                    let _ = writer.write_event(ev);
                }
            }
        }
        buf.clear();
    }
    writer.into_inner()
}

fn filter_drawing_anchors(xml: &[u8], remove_all_shapes: bool) -> (Vec<u8>, usize) {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);

    let mut in_anchor = false;
    let mut anchor_depth = 0usize;
    let mut anchor_events: Vec<Event<'static>> = Vec::new();
    let mut removed_count = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ln = local_name(e.name().into_inner());
                if !in_anchor
                    && matches!(ln, b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor")
                {
                    in_anchor = true;
                    anchor_depth = 1;
                    anchor_events.clear();
                    anchor_events.push(Event::Start(e.into_owned()));
                } else if in_anchor {
                    anchor_depth += 1;
                    anchor_events.push(Event::Start(e.into_owned()));
                } else {
                    let _ = writer.write_event(Event::Start(e));
                }
            }
            Ok(Event::End(e)) => {
                if in_anchor {
                    anchor_events.push(Event::End(e.into_owned()));
                    anchor_depth -= 1;
                    if anchor_depth == 0 {
                        in_anchor = false;
                        if should_remove_anchor(&anchor_events, remove_all_shapes) {
                            removed_count += 1;
                        } else {
                            for ev in anchor_events.drain(..) {
                                let _ = writer.write_event(ev);
                            }
                        }
                    }
                } else {
                    let _ = writer.write_event(Event::End(e));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                if in_anchor {
                    anchor_events.push(ev.into_owned());
                } else {
                    let _ = writer.write_event(ev);
                }
            }
        }
        buf.clear();
    }
    (writer.into_inner(), removed_count)
}

fn should_remove_anchor(events: &[Event<'static>], remove_all_shapes: bool) -> bool {
    let mut has_shape = false;
    let mut has_pic_or_chart = false;
    let mut is_hidden = false;
    let mut from_col = -1i64;
    let mut from_row = -1i64;
    let mut from_col_off = 0i64;
    let mut from_row_off = 0i64;
    let mut to_col = -1i64;
    let mut to_row = -1i64;
    let mut to_col_off = 0i64;
    let mut to_row_off = 0i64;
    let mut ext_cx = -1i64;
    let mut ext_cy = -1i64;
    let mut section = 0u8;
    let mut cur_tag: Vec<u8> = Vec::new();

    for ev in events {
        match ev {
            Event::Start(e) => {
                let n = local_name(e.name().into_inner());
                match n {
                    b"from" => section = 1,
                    b"to" => section = 2,
                    b"sp" | b"cxnSp" | b"grpSp" => has_shape = true,
                    b"pic" | b"graphicFrame" => has_pic_or_chart = true,
                    b"cNvPr" => {
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"hidden" {
                                let v = attr.unescape_value().unwrap_or_default();
                                if v == "1" || v.eq_ignore_ascii_case("true") {
                                    is_hidden = true;
                                }
                            }
                        }
                    }
                    b"ext" => {
                        for attr in e.attributes().flatten() {
                            match local_name(attr.key.as_ref()) {
                                b"cx" => ext_cx = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1),
                                b"cy" => ext_cy = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1),
                                _ => {}
                            }
                        }
                    }
                    _ => {}
                }
                cur_tag = n.to_vec();
            }
            Event::Empty(e) => {
                let n = local_name(e.name().into_inner());
                if n == b"cNvPr" {
                    for attr in e.attributes().flatten() {
                        if local_name(attr.key.as_ref()) == b"hidden" {
                            let v = attr.unescape_value().unwrap_or_default();
                            if v == "1" || v.eq_ignore_ascii_case("true") {
                                is_hidden = true;
                            }
                        }
                    }
                } else if n == b"ext" {
                    for attr in e.attributes().flatten() {
                        match local_name(attr.key.as_ref()) {
                            b"cx" => ext_cx = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1),
                            b"cy" => ext_cy = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1),
                            _ => {}
                        }
                    }
                }
            }
            Event::Text(t) if section > 0 => {
                if let Ok(v) = t.unescape().unwrap_or_default().trim().parse::<i64>() {
                    match (section, cur_tag.as_slice()) {
                        (1, b"col") => from_col = v,
                        (1, b"row") => from_row = v,
                        (1, b"colOff") => from_col_off = v,
                        (1, b"rowOff") => from_row_off = v,
                        (2, b"col") => to_col = v,
                        (2, b"row") => to_row = v,
                        (2, b"colOff") => to_col_off = v,
                        (2, b"rowOff") => to_row_off = v,
                        _ => {}
                    }
                }
            }
            Event::End(e) => {
                let n = local_name(e.name().into_inner());
                if n == b"from" || n == b"to" {
                    section = 0;
                }
                cur_tag.clear();
            }
            _ => {}
        }
    }

    if !has_shape || has_pic_or_chart {
        return false;
    }
    if remove_all_shapes {
        return true;
    }
    let zero_two_cell = from_col >= 0
        && to_col >= 0
        && from_col == to_col
        && from_row == to_row
        && from_col_off == to_col_off
        && from_row_off == to_row_off;
    let zero_ext = ext_cx == 0 || ext_cy == 0;
    is_hidden || zero_two_cell || zero_ext
}

fn filter_vml_shapes(vml: &[u8], remove_controls: bool, remove_notes: bool) -> (Vec<u8>, usize, bool) {
    let text = String::from_utf8_lossy(vml);
    let mut out = String::with_capacity(text.len());
    let mut pos = 0usize;
    let mut removed = 0usize;
    let mut kept_shapes = 0usize;

    while let Some(rel_start) = text[pos..].find("<v:shape") {
        let abs_start = pos + rel_start;
        // Check tag boundary (<v:shape vs <v:shapetype)
        let after = text[abs_start + 8..].chars().next().unwrap_or(' ');
        if after != ' ' && after != '\t' && after != '\r' && after != '\n' && after != '>' {
            out.push_str(&text[pos..abs_start + 8]);
            pos = abs_start + 8;
            continue;
        }
        out.push_str(&text[pos..abs_start]);
        if let Some(rel_end) = text[abs_start..].find("</v:shape>") {
            let abs_end = abs_start + rel_end + "</v:shape>".len();
            let block = &text[abs_start..abs_end];
            let is_note = block.contains("ObjectType=\"Note\"");
            let drop_it = (is_note && remove_notes) || (!is_note && remove_controls);
            if drop_it {
                removed += 1;
            } else {
                kept_shapes += 1;
                out.push_str(block);
            }
            pos = abs_end;
        } else {
            out.push_str(&text[abs_start..]);
            pos = text.len();
            break;
        }
    }
    out.push_str(&text[pos..]);
    (out.into_bytes(), removed, kept_shapes > 0)
}

fn prune_unreferenced_media(entries: &mut HashMap<String, Vec<u8>>) {
    let mut referenced: HashSet<String> = HashSet::new();
    for (k, v) in entries.iter() {
        if k.to_ascii_lowercase().ends_with(".rels") {
            let owner = rels_owner_part(k);
            for r in parse_rels(v) {
                if !r.target_mode.eq_ignore_ascii_case("External") {
                    referenced.insert(resolve_rel_target(&owner, &r.target).to_ascii_lowercase());
                }
            }
        }
    }
    let to_remove: Vec<String> = entries
        .keys()
        .filter(|k| {
            let low = k.to_ascii_lowercase();
            (low.starts_with("xl/media/") || low.starts_with("xl/charts/"))
                && !referenced.contains(&low)
        })
        .cloned()
        .collect();
    for k in to_remove {
        entries.remove(&k);
    }
}

fn rels_owner_part(rels_path: &str) -> String {
    if rels_path.eq_ignore_ascii_case("_rels/.rels") {
        return String::new();
    }
    if let Some(idx) = rels_path.rfind("/_rels/") {
        let dir = &rels_path[..idx];
        let fname = &rels_path[idx + 7..];
        let base = fname.strip_suffix(".rels").unwrap_or(fname);
        if dir.is_empty() {
            base.to_string()
        } else {
            format!("{}/{}", dir, base)
        }
    } else {
        String::new()
    }
}

fn update_rels_for_renamed_media(
    entries: &mut HashMap<String, Vec<u8>>,
    renamed: &HashMap<String, String>,
) {
    let rels_keys: Vec<String> = entries
        .keys()
        .filter(|k| k.to_ascii_lowercase().ends_with(".rels"))
        .cloned()
        .collect();

    for rk in rels_keys {
        let owner = rels_owner_part(&rk);
        let data = match entries.get(&rk) {
            Some(d) => d.clone(),
            None => continue,
        };
        let mut reader = Reader::from_reader(data.as_slice());
        reader.config_mut().trim_text(false);
        let mut writer = Writer::new(Vec::with_capacity(data.len()));
        let mut buf = Vec::with_capacity(512);
        let mut changed = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) => {
                    let ev = rewrite_rel_target(&e, &owner, renamed, &mut changed);
                    let _ = writer.write_event(Event::Start(ev));
                }
                Ok(Event::Empty(e)) => {
                    let ev = rewrite_rel_target(&e, &owner, renamed, &mut changed);
                    let _ = writer.write_event(Event::Empty(ev));
                }
                Ok(Event::Eof) | Err(_) => break,
                Ok(ev) => {
                    let _ = writer.write_event(ev);
                }
            }
            buf.clear();
        }
        if changed {
            entries.insert(rk, writer.into_inner());
        }
    }
}

fn rewrite_rel_target<'a>(
    e: &BytesStart<'a>,
    owner: &str,
    renamed: &HashMap<String, String>,
    changed: &mut bool,
) -> BytesStart<'static> {
    if local_name(e.name().into_inner()) != b"Relationship" {
        return e.clone().into_owned();
    }
    let name_str = String::from_utf8_lossy(e.name().into_inner()).into_owned();
    let mut new_e = BytesStart::new(name_str);
    for attr in e.attributes().flatten() {
        let k_str = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let v_str = attr.unescape_value().unwrap_or_default().to_string();
        if local_name(attr.key.as_ref()) == b"Target" {
            let resolved = resolve_rel_target(owner, &v_str);
            if let Some(new_full) = renamed.get(&resolved) {
                let old_fname = resolved.rsplit('/').next().unwrap_or("");
                let new_fname = new_full.rsplit('/').next().unwrap_or("");
                let new_target = if !old_fname.is_empty() && v_str.ends_with(old_fname) {
                    format!("{}{}", &v_str[..v_str.len() - old_fname.len()], new_fname)
                } else {
                    format!("/{}", new_full)
                };
                new_e.push_attribute((k_str.as_str(), new_target.as_str()));
                *changed = true;
                continue;
            }
        }
        new_e.push_attribute((k_str.as_str(), v_str.as_str()));
    }
    new_e
}

fn ensure_content_type_default(
    entries: &mut HashMap<String, Vec<u8>>,
    ext: &str,
    content_type: &str,
) {
    let ct_bytes = match entries.get("[Content_Types].xml") {
        Some(b) => b.clone(),
        None => return,
    };
    let text = String::from_utf8_lossy(&ct_bytes);
    let needle = format!("Extension=\"{}\"", ext);
    if text.to_ascii_lowercase().contains(&needle.to_ascii_lowercase()) {
        return;
    }
    if let Some(idx) = text.find("</Types>") {
        let mut updated = String::with_capacity(text.len() + 80);
        updated.push_str(&text[..idx]);
        updated.push_str(&format!(
            "<Default Extension=\"{}\" ContentType=\"{}\"/>",
            ext, content_type
        ));
        updated.push_str(&text[idx..]);
        entries.insert("[Content_Types].xml".to_string(), updated.into_bytes());
    }
}

fn trim_worksheet_ghost_cells(xml: &[u8]) -> (Vec<u8>, usize, usize) {
    // Pass 1: find true data bounds
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(1024);
    let mut max_data_row = 0u32;
    let mut max_data_col = 0u32;
    let mut cur_row = 0u32;
    let mut cell_col = 0u32;
    let mut in_cell = false;
    let mut cell_has_val = false;
    let mut total_rows = 0usize;
    let mut max_any_row = 0u32;
    let mut max_any_col = 0u32;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => match local_name(e.name().into_inner()) {
                b"row" => {
                    total_rows += 1;
                    cur_row += 1;
                    for attr in e.attributes().flatten() {
                        if local_name(attr.key.as_ref()) == b"r" {
                            if let Ok(r) = attr.unescape_value().unwrap_or_default().parse::<u32>() {
                                cur_row = r;
                            }
                        }
                    }
                    if cur_row > max_any_row {
                        max_any_row = cur_row;
                    }
                }
                b"c" => {
                    in_cell = true;
                    cell_has_val = false;
                    cell_col = 0;
                    for attr in e.attributes().flatten() {
                        if local_name(attr.key.as_ref()) == b"r" {
                            if let Some((r, c)) = parse_cell_ref(&attr.unescape_value().unwrap_or_default()) {
                                cell_col = c;
                                if r > max_any_row { max_any_row = r; }
                                if c > max_any_col { max_any_col = c; }
                            }
                        }
                    }
                }
                b"v" | b"f" | b"is" if in_cell => cell_has_val = true,
                _ => {}
            },
            Ok(Event::Empty(e)) => match local_name(e.name().into_inner()) {
                b"row" => {
                    total_rows += 1;
                    cur_row += 1;
                    for attr in e.attributes().flatten() {
                        if local_name(attr.key.as_ref()) == b"r" {
                            if let Ok(r) = attr.unescape_value().unwrap_or_default().parse::<u32>() {
                                cur_row = r;
                            }
                        }
                    }
                    if cur_row > max_any_row { max_any_row = cur_row; }
                }
                b"c" => {
                    for attr in e.attributes().flatten() {
                        if local_name(attr.key.as_ref()) == b"r" {
                            if let Some((r, c)) = parse_cell_ref(&attr.unescape_value().unwrap_or_default()) {
                                if r > max_any_row { max_any_row = r; }
                                if c > max_any_col { max_any_col = c; }
                            }
                        }
                    }
                }
                _ => {}
            },
            Ok(Event::End(e)) if local_name(e.name().into_inner()) == b"c" && in_cell => {
                in_cell = false;
                if cell_has_val {
                    if cur_row > max_data_row { max_data_row = cur_row; }
                    if cell_col > max_data_col { max_data_col = cell_col; }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    if total_rows == 0 || (max_any_row <= max_data_row && max_any_col <= max_data_col) {
        return (xml.to_vec(), 0, 0);
    }

    let new_dim = if max_data_row > 0 && max_data_col > 0 {
        format!("A1:{}{}", col_index_to_letters(max_data_col), max_data_row)
    } else {
        "A1".to_string()
    };

    // Pass 2: streaming rewrite
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    buf.clear();

    let mut cur_r = 0u32;
    let mut skip_row_depth = 0usize;
    let mut rows_removed = 0usize;
    let mut cells_removed = 0usize;

    // Buffer a cell when col > max_data_col inside a kept row to check if it's empty
    let mut buf_cell = false;
    let mut cell_events: Vec<Event<'static>> = Vec::new();
    let mut cell_depth = 0usize;
    let mut cell_non_empty = false;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                if skip_row_depth > 0 {
                    if local_name(e.name().into_inner()) == b"c" {
                        cells_removed += 1;
                    }
                    skip_row_depth += 1;
                } else if buf_cell {
                    let ln = local_name(e.name().into_inner());
                    if matches!(ln, b"v" | b"f" | b"is") {
                        cell_non_empty = true;
                    }
                    cell_depth += 1;
                    cell_events.push(Event::Start(e.into_owned()));
                } else {
                    let ln = local_name(e.name().into_inner());
                    if ln == b"dimension" {
                        let mut ne = BytesStart::new(String::from_utf8_lossy(e.name().into_inner()).into_owned());
                        ne.push_attribute(("ref", new_dim.as_str()));
                        let _ = writer.write_event(Event::Start(ne));
                    } else if ln == b"row" {
                        cur_r += 1;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Ok(r) = attr.unescape_value().unwrap_or_default().parse::<u32>() {
                                    cur_r = r;
                                }
                            }
                        }
                        if cur_r > max_data_row {
                            skip_row_depth = 1;
                            rows_removed += 1;
                        } else {
                            let _ = writer.write_event(Event::Start(e));
                        }
                    } else if ln == b"c" {
                        let mut col = 0u32;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Some((_, c)) = parse_cell_ref(&attr.unescape_value().unwrap_or_default()) {
                                    col = c;
                                }
                            }
                        }
                        if col > max_data_col {
                            buf_cell = true;
                            cell_depth = 1;
                            cell_non_empty = false;
                            cell_events.clear();
                            cell_events.push(Event::Start(e.into_owned()));
                        } else {
                            let _ = writer.write_event(Event::Start(e));
                        }
                    } else {
                        let _ = writer.write_event(Event::Start(e));
                    }
                }
            }
            Ok(Event::Empty(e)) => {
                if skip_row_depth > 0 {
                    if local_name(e.name().into_inner()) == b"c" {
                        cells_removed += 1;
                    }
                } else if buf_cell {
                    cell_events.push(Event::Empty(e.into_owned()));
                } else {
                    let ln = local_name(e.name().into_inner());
                    if ln == b"dimension" {
                        let mut ne = BytesStart::new(String::from_utf8_lossy(e.name().into_inner()).into_owned());
                        ne.push_attribute(("ref", new_dim.as_str()));
                        let _ = writer.write_event(Event::Empty(ne));
                    } else if ln == b"row" {
                        cur_r += 1;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Ok(r) = attr.unescape_value().unwrap_or_default().parse::<u32>() {
                                    cur_r = r;
                                }
                            }
                        }
                        if cur_r > max_data_row {
                            rows_removed += 1;
                        } else {
                            let _ = writer.write_event(Event::Empty(e));
                        }
                    } else if ln == b"c" {
                        let mut col = 0u32;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Some((_, c)) = parse_cell_ref(&attr.unescape_value().unwrap_or_default()) {
                                    col = c;
                                }
                            }
                        }
                        if col > max_data_col {
                            cells_removed += 1;
                        } else {
                            let _ = writer.write_event(Event::Empty(e));
                        }
                    } else {
                        let _ = writer.write_event(Event::Empty(e));
                    }
                }
            }
            Ok(Event::End(e)) => {
                if skip_row_depth > 0 {
                    skip_row_depth -= 1;
                } else if buf_cell {
                    cell_events.push(Event::End(e.into_owned()));
                    cell_depth -= 1;
                    if cell_depth == 0 {
                        buf_cell = false;
                        if cell_non_empty {
                            for ev in cell_events.drain(..) {
                                let _ = writer.write_event(ev);
                            }
                        } else {
                            cells_removed += 1;
                            cell_events.clear();
                        }
                    }
                } else {
                    let _ = writer.write_event(Event::End(e));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                if skip_row_depth == 0 {
                    if buf_cell {
                        cell_events.push(ev.into_owned());
                    } else {
                        let _ = writer.write_event(ev);
                    }
                }
            }
        }
        buf.clear();
    }

    (writer.into_inner(), rows_removed, cells_removed)
}

fn clean_unused_styles(
    entries: &mut HashMap<String, Vec<u8>>,
    all_sheets: &[(String, String)],
) -> Option<(usize, usize)> {
    let styles_xml = entries.get("xl/styles.xml")?.clone();

    // 1. Collect all referenced style indices across all worksheets
    let mut used_s: HashSet<usize> = HashSet::new();
    used_s.insert(0);
    for (_, sp) in all_sheets {
        if let Some(ws) = entries.get(sp) {
            let mut reader = Reader::from_reader(ws.as_slice());
            let mut buf = Vec::with_capacity(512);
            loop {
                match reader.read_event_into(&mut buf) {
                    Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                        let ln = local_name(e.name().into_inner());
                        if ln == b"c" || ln == b"row" {
                            for attr in e.attributes().flatten() {
                                if local_name(attr.key.as_ref()) == b"s" {
                                    if let Ok(v) = attr.unescape_value().unwrap_or_default().parse::<usize>() {
                                        used_s.insert(v);
                                    }
                                }
                            }
                        } else if ln == b"col" {
                            for attr in e.attributes().flatten() {
                                if local_name(attr.key.as_ref()) == b"style" {
                                    if let Ok(v) = attr.unescape_value().unwrap_or_default().parse::<usize>() {
                                        used_s.insert(v);
                                    }
                                }
                            }
                        }
                    }
                    Ok(Event::Eof) | Err(_) => break,
                    _ => {}
                }
                buf.clear();
            }
        }
    }

    // 2. Parse <cellXfs> entries in xl/styles.xml and deduplicate
    let (new_styles, old_count, new_count, remap) = rewrite_styles_cell_xfs(&styles_xml, &used_s)?;
    if new_count >= old_count {
        return Some((old_count, old_count));
    }
    entries.insert("xl/styles.xml".to_string(), new_styles);

    // 3. Remap s="..." and style="..." across all worksheets
    for (_, sp) in all_sheets {
        if let Some(ws) = entries.get(sp).cloned() {
            let remapped = remap_worksheet_styles(&ws, &remap);
            entries.insert(sp.clone(), remapped);
        }
    }

    Some((old_count, new_count))
}

fn rewrite_styles_cell_xfs(
    xml: &[u8],
    used_s: &HashSet<usize>,
) -> Option<(Vec<u8>, usize, usize, HashMap<usize, usize>)> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);

    let mut in_cell_xfs = false;
    let mut xfs_start_name = String::new();
    let mut xf_raw_items: Vec<Vec<u8>> = Vec::new();
    let mut collecting_xf = false;
    let mut xf_depth = 0usize;
    let mut cur_xf_writer: Option<Writer<Vec<u8>>> = None;

    let mut old_count = 0usize;
    let mut new_count = 0usize;
    let mut remap: HashMap<usize, usize> = HashMap::new();
    let mut found_cell_xfs = false;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ln = local_name(e.name().into_inner());
                if !in_cell_xfs && ln == b"cellXfs" {
                    in_cell_xfs = true;
                    found_cell_xfs = true;
                    xfs_start_name = String::from_utf8_lossy(e.name().into_inner()).into_owned();
                    xf_raw_items.clear();
                } else if in_cell_xfs && !collecting_xf && ln == b"xf" {
                    collecting_xf = true;
                    xf_depth = 1;
                    let mut w = Writer::new(Vec::with_capacity(128));
                    let _ = w.write_event(Event::Start(e));
                    cur_xf_writer = Some(w);
                } else if collecting_xf {
                    xf_depth += 1;
                    if let Some(w) = cur_xf_writer.as_mut() {
                        let _ = w.write_event(Event::Start(e));
                    }
                } else if !in_cell_xfs {
                    let _ = writer.write_event(Event::Start(e));
                }
            }
            Ok(Event::Empty(e)) => {
                let ln = local_name(e.name().into_inner());
                if in_cell_xfs && !collecting_xf && ln == b"xf" {
                    let mut w = Writer::new(Vec::with_capacity(128));
                    let _ = w.write_event(Event::Empty(e));
                    xf_raw_items.push(w.into_inner());
                } else if collecting_xf {
                    if let Some(w) = cur_xf_writer.as_mut() {
                        let _ = w.write_event(Event::Empty(e));
                    }
                } else if !in_cell_xfs {
                    let _ = writer.write_event(Event::Empty(e));
                }
            }
            Ok(Event::End(e)) => {
                let ln = local_name(e.name().into_inner());
                if collecting_xf {
                    if let Some(w) = cur_xf_writer.as_mut() {
                        let _ = w.write_event(Event::End(e));
                    }
                    xf_depth -= 1;
                    if xf_depth == 0 {
                        collecting_xf = false;
                        if let Some(w) = cur_xf_writer.take() {
                            xf_raw_items.push(w.into_inner());
                        }
                    }
                } else if in_cell_xfs && ln == b"cellXfs" {
                    in_cell_xfs = false;
                    old_count = xf_raw_items.len();
                    let mut dedup_map: HashMap<Vec<u8>, usize> = HashMap::new();
                    let mut kept: Vec<Vec<u8>> = Vec::new();
                    for (old_idx, raw) in xf_raw_items.iter().enumerate() {
                        if old_idx != 0 && !used_s.contains(&old_idx) {
                            continue;
                        }
                        if let Some(&existing_new) = dedup_map.get(raw) {
                            remap.insert(old_idx, existing_new);
                        } else {
                            let ni = kept.len();
                            dedup_map.insert(raw.clone(), ni);
                            kept.push(raw.clone());
                            remap.insert(old_idx, ni);
                        }
                    }
                    new_count = kept.len();
                    let mut start_el = BytesStart::new(xfs_start_name.as_str());
                    let cnt_str = new_count.to_string();
                    start_el.push_attribute(("count", cnt_str.as_str()));
                    let _ = writer.write_event(Event::Start(start_el));
                    for item in &kept {
                        let _ = writer.get_mut().write_all(item);
                    }
                    let _ = writer.write_event(Event::End(BytesEnd::new(xfs_start_name.as_str())));
                } else {
                    let _ = writer.write_event(Event::End(e));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                if collecting_xf {
                    if let Some(w) = cur_xf_writer.as_mut() {
                        let _ = w.write_event(ev);
                    }
                } else if !in_cell_xfs {
                    let _ = writer.write_event(ev);
                }
            }
        }
        buf.clear();
    }

    if !found_cell_xfs {
        return None;
    }
    Some((writer.into_inner(), old_count, new_count, remap))
}

fn remap_worksheet_styles(xml: &[u8], remap: &HashMap<usize, usize>) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ne = rewrite_style_attr(&e, remap);
                let _ = writer.write_event(Event::Start(ne));
            }
            Ok(Event::Empty(e)) => {
                let ne = rewrite_style_attr(&e, remap);
                let _ = writer.write_event(Event::Empty(ne));
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                let _ = writer.write_event(ev);
            }
        }
        buf.clear();
    }
    writer.into_inner()
}

fn rewrite_style_attr<'a>(
    e: &BytesStart<'a>,
    remap: &HashMap<usize, usize>,
) -> BytesStart<'static> {
    let ln = local_name(e.name().into_inner());
    let target_attr: &[u8] = if ln == b"c" || ln == b"row" {
        b"s"
    } else if ln == b"col" {
        b"style"
    } else {
        return e.clone().into_owned();
    };
    let name_str = String::from_utf8_lossy(e.name().into_inner()).into_owned();
    let mut ne = BytesStart::new(name_str);
    for attr in e.attributes().flatten() {
        let k = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let v = attr.unescape_value().unwrap_or_default().to_string();
        if local_name(attr.key.as_ref()) == target_attr {
            if let Ok(old_i) = v.parse::<usize>() {
                let new_i = remap.get(&old_i).copied().unwrap_or(0);
                let ns = new_i.to_string();
                ne.push_attribute((k.as_str(), ns.as_str()));
                continue;
            }
        }
        ne.push_attribute((k.as_str(), v.as_str()));
    }
    ne
}

fn clean_shared_strings(
    entries: &mut HashMap<String, Vec<u8>>,
    all_sheets: &[(String, String)],
) -> Option<(usize, usize)> {
    let ss_xml = entries.get("xl/sharedStrings.xml")?.clone();

    // 1. Collect all referenced shared string indices
    let mut used_si: HashSet<usize> = HashSet::new();
    for (_, sp) in all_sheets {
        if let Some(ws) = entries.get(sp) {
            let mut reader = Reader::from_reader(ws.as_slice());
            let mut buf = Vec::with_capacity(512);
            let mut in_shared_cell = false;
            let mut in_v = false;
            loop {
                match reader.read_event_into(&mut buf) {
                    Ok(Event::Start(e)) => {
                        let ln = local_name(e.name().into_inner());
                        if ln == b"c" {
                            in_shared_cell = e.attributes().flatten().any(|a| {
                                local_name(a.key.as_ref()) == b"t"
                                    && a.unescape_value().unwrap_or_default() == "s"
                            });
                        } else if ln == b"v" && in_shared_cell {
                            in_v = true;
                        }
                    }
                    Ok(Event::Text(t)) if in_v => {
                        if let Ok(idx) = t.unescape().unwrap_or_default().trim().parse::<usize>() {
                            used_si.insert(idx);
                        }
                    }
                    Ok(Event::End(e)) => {
                        let ln = local_name(e.name().into_inner());
                        if ln == b"v" { in_v = false; }
                        if ln == b"c" { in_shared_cell = false; }
                    }
                    Ok(Event::Eof) | Err(_) => break,
                    _ => {}
                }
                buf.clear();
            }
        }
    }

    // 2. Filter <si> entries
    let mut reader = Reader::from_reader(ss_xml.as_slice());
    reader.config_mut().trim_text(false);
    let mut buf = Vec::with_capacity(512);
    let mut si_items: Vec<Vec<u8>> = Vec::new();
    let mut in_si = false;
    let mut si_depth = 0usize;
    let mut cur_w: Option<Writer<Vec<u8>>> = None;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                if !in_si && local_name(e.name().into_inner()) == b"si" {
                    in_si = true;
                    si_depth = 1;
                    let mut w = Writer::new(Vec::with_capacity(64));
                    let _ = w.write_event(Event::Start(e));
                    cur_w = Some(w);
                } else if in_si {
                    si_depth += 1;
                    if let Some(w) = cur_w.as_mut() {
                        let _ = w.write_event(Event::Start(e));
                    }
                }
            }
            Ok(Event::Empty(e)) => {
                if !in_si && local_name(e.name().into_inner()) == b"si" {
                    let mut w = Writer::new(Vec::with_capacity(16));
                    let _ = w.write_event(Event::Empty(e));
                    si_items.push(w.into_inner());
                } else if in_si {
                    if let Some(w) = cur_w.as_mut() {
                        let _ = w.write_event(Event::Empty(e));
                    }
                }
            }
            Ok(Event::End(e)) if in_si => {
                if let Some(w) = cur_w.as_mut() {
                    let _ = w.write_event(Event::End(e));
                }
                si_depth -= 1;
                if si_depth == 0 {
                    in_si = false;
                    if let Some(w) = cur_w.take() {
                        si_items.push(w.into_inner());
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) if in_si => {
                if let Some(w) = cur_w.as_mut() {
                    let _ = w.write_event(ev);
                }
            }
            _ => {}
        }
        buf.clear();
    }

    let old_cnt = si_items.len();
    if old_cnt == 0 || used_si.len() >= old_cnt {
        return Some((old_cnt, old_cnt));
    }

    let mut remap: HashMap<usize, usize> = HashMap::new();
    let mut kept: Vec<&[u8]> = Vec::new();
    for (i, raw) in si_items.iter().enumerate() {
        if used_si.contains(&i) {
            remap.insert(i, kept.len());
            kept.push(raw.as_slice());
        }
    }
    let new_cnt = kept.len();
    if new_cnt >= old_cnt {
        return Some((old_cnt, old_cnt));
    }

    let mut out = Vec::with_capacity(ss_xml.len());
    let header = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{}\" uniqueCount=\"{}\">",
        new_cnt, new_cnt
    );
    out.extend_from_slice(header.as_bytes());
    for item in kept {
        out.extend_from_slice(item);
    }
    out.extend_from_slice(b"</sst>");
    entries.insert("xl/sharedStrings.xml".to_string(), out);

    // 3. Remap <v> indices in all worksheets for t="s" cells
    for (_, sp) in all_sheets {
        if let Some(ws) = entries.get(sp).cloned() {
            let remapped = remap_worksheet_shared_strings(&ws, &remap);
            entries.insert(sp.clone(), remapped);
        }
    }

    Some((old_cnt, new_cnt))
}

fn remap_worksheet_shared_strings(xml: &[u8], remap: &HashMap<usize, usize>) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);
    let mut in_shared_cell = false;
    let mut in_v = false;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"c" {
                    in_shared_cell = e.attributes().flatten().any(|a| {
                        local_name(a.key.as_ref()) == b"t"
                            && a.unescape_value().unwrap_or_default() == "s"
                    });
                } else if ln == b"v" && in_shared_cell {
                    in_v = true;
                }
                let _ = writer.write_event(Event::Start(e));
            }
            Ok(Event::Text(t)) if in_v => {
                let s = t.unescape().unwrap_or_default();
                if let Ok(old_i) = s.trim().parse::<usize>() {
                    if let Some(&new_i) = remap.get(&old_i) {
                        let ns = new_i.to_string();
                        let _ = writer.write_event(Event::Text(BytesText::new(&ns)));
                        buf.clear();
                        continue;
                    }
                }
                let _ = writer.write_event(Event::Text(t));
            }
            Ok(Event::End(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"v" { in_v = false; }
                if ln == b"c" { in_shared_cell = false; }
                let _ = writer.write_event(Event::End(e));
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                let _ = writer.write_event(ev);
            }
        }
        buf.clear();
    }
    writer.into_inner()
}

fn clean_broken_defined_names(xml: &[u8]) -> (Vec<u8>, usize) {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);

    let mut in_container = false;
    let mut container_start: Option<BytesStart<'static>> = None;
    let mut kept_items: Vec<Vec<Event<'static>>> = Vec::new();
    let mut in_dn = false;
    let mut dn_events: Vec<Event<'static>> = Vec::new();
    let mut dn_text = String::new();
    let mut removed = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"definedNames" {
                    in_container = true;
                    container_start = Some(e.into_owned());
                    kept_items.clear();
                } else if in_container && ln == b"definedName" {
                    in_dn = true;
                    dn_text.clear();
                    dn_events.clear();
                    dn_events.push(Event::Start(e.into_owned()));
                } else if in_dn {
                    dn_events.push(Event::Start(e.into_owned()));
                } else {
                    let _ = writer.write_event(Event::Start(e));
                }
            }
            Ok(Event::Empty(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"definedNames" {
                    // Drop empty <definedNames/>
                } else if in_container && ln == b"definedName" {
                    removed += 1;
                } else if in_dn {
                    dn_events.push(Event::Empty(e.into_owned()));
                } else {
                    let _ = writer.write_event(Event::Empty(e));
                }
            }
            Ok(Event::Text(t)) if in_dn => {
                if let Ok(s) = t.unescape() {
                    dn_text.push_str(&s);
                }
                dn_events.push(Event::Text(t.into_owned()));
            }
            Ok(Event::End(e)) => {
                let ln = local_name(e.name().into_inner());
                if in_dn && ln == b"definedName" {
                    in_dn = false;
                    dn_events.push(Event::End(e.into_owned()));
                    if dn_text.contains("#REF!") || dn_text.trim().is_empty() {
                        removed += 1;
                    } else {
                        kept_items.push(std::mem::take(&mut dn_events));
                    }
                } else if in_container && ln == b"definedNames" {
                    in_container = false;
                    if !kept_items.is_empty() {
                        if let Some(st) = container_start.take() {
                            let _ = writer.write_event(Event::Start(st));
                        }
                        for item in kept_items.drain(..) {
                            for ev in item {
                                let _ = writer.write_event(ev);
                            }
                        }
                        let _ = writer.write_event(Event::End(e));
                    }
                } else if in_dn {
                    dn_events.push(Event::End(e.into_owned()));
                } else {
                    let _ = writer.write_event(Event::End(e));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                if in_dn {
                    dn_events.push(ev.into_owned());
                } else if !in_container {
                    let _ = writer.write_event(ev);
                }
            }
        }
        buf.clear();
    }
    (writer.into_inner(), removed)
}

fn strip_pagesetup_rid(xml: &[u8]) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if local_name(e.name().into_inner()) == b"pageSetup" => {
                let ne = drop_rid_attr(&e);
                let _ = writer.write_event(Event::Start(ne));
            }
            Ok(Event::Empty(e)) if local_name(e.name().into_inner()) == b"pageSetup" => {
                let ne = drop_rid_attr(&e);
                let _ = writer.write_event(Event::Empty(ne));
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                let _ = writer.write_event(ev);
            }
        }
        buf.clear();
    }
    writer.into_inner()
}

fn drop_rid_attr<'a>(e: &BytesStart<'a>) -> BytesStart<'static> {
    let name_str = String::from_utf8_lossy(e.name().into_inner()).into_owned();
    let mut ne = BytesStart::new(name_str);
    for attr in e.attributes().flatten() {
        if local_name(attr.key.as_ref()) == b"id" {
            continue;
        }
        let k = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let v = attr.unescape_value().unwrap_or_default().to_string();
        ne.push_attribute((k.as_str(), v.as_str()));
    }
    ne
}

pub fn sync_rels_and_content_types(entries: &mut HashMap<String, Vec<u8>>) {
    let existing_lower: HashSet<String> = entries
        .keys()
        .map(|k| k.to_ascii_lowercase())
        .collect();

    // 1. Prune broken relationships in every .rels file
    let rels_keys: Vec<String> = entries
        .keys()
        .filter(|k| k.to_ascii_lowercase().ends_with(".rels"))
        .cloned()
        .collect();

    for rk in rels_keys {
        let owner = rels_owner_part(&rk);
        // If owner part itself was deleted (except root _rels/.rels), remove this .rels
        if !owner.is_empty() && !existing_lower.contains(&owner.to_ascii_lowercase()) {
            entries.remove(&rk);
            continue;
        }
        let data = match entries.get(&rk) {
            Some(d) => d.clone(),
            None => continue,
        };
        let mut reader = Reader::from_reader(data.as_slice());
        reader.config_mut().trim_text(false);
        let mut writer = Writer::new(Vec::with_capacity(data.len()));
        let mut buf = Vec::with_capacity(512);
        let mut changed = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) if local_name(e.name().into_inner()) == b"Relationship" => {
                    if rel_exists(&e, &owner, &existing_lower) {
                        let _ = writer.write_event(Event::Start(e));
                    } else {
                        changed = true;
                        // skip until End
                        let mut skip_buf = Vec::new();
                        while let Ok(ev2) = reader.read_event_into(&mut skip_buf) {
                            if matches!(ev2, Event::End(_) | Event::Eof) {
                                break;
                            }
                            skip_buf.clear();
                        }
                    }
                }
                Ok(Event::Empty(e)) if local_name(e.name().into_inner()) == b"Relationship" => {
                    if rel_exists(&e, &owner, &existing_lower) {
                        let _ = writer.write_event(Event::Empty(e));
                    } else {
                        changed = true;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                Ok(ev) => {
                    let _ = writer.write_event(ev);
                }
            }
            buf.clear();
        }
        if changed {
            entries.insert(rk, writer.into_inner());
        }
    }

    // 2. Prune <Override PartName="..."/> in [Content_Types].xml for removed parts
    if let Some(ct_data) = entries.get("[Content_Types].xml").cloned() {
        let existing_now: HashSet<String> = entries
            .keys()
            .map(|k| k.to_ascii_lowercase())
            .collect();
        let mut reader = Reader::from_reader(ct_data.as_slice());
        reader.config_mut().trim_text(false);
        let mut writer = Writer::new(Vec::with_capacity(ct_data.len()));
        let mut buf = Vec::with_capacity(512);
        let mut changed = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(e)) if local_name(e.name().into_inner()) == b"Override" => {
                    let part = e
                        .attributes()
                        .flatten()
                        .find(|a| local_name(a.key.as_ref()) == b"PartName")
                        .map(|a| normalize_zip_path(&a.unescape_value().unwrap_or_default()).to_ascii_lowercase())
                        .unwrap_or_default();
                    if part.is_empty() || existing_now.contains(&part) {
                        let _ = writer.write_event(Event::Empty(e));
                    } else {
                        changed = true;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                Ok(ev) => {
                    let _ = writer.write_event(ev);
                }
            }
            buf.clear();
        }
        if changed {
            entries.insert("[Content_Types].xml".to_string(), writer.into_inner());
        }
    }
}

fn rel_exists(e: &BytesStart<'_>, owner: &str, existing_lower: &HashSet<String>) -> bool {
    let mut target = String::new();
    let mut is_external = false;
    for attr in e.attributes().flatten() {
        match local_name(attr.key.as_ref()) {
            b"Target" => target = attr.unescape_value().unwrap_or_default().to_string(),
            b"TargetMode" => {
                if attr.unescape_value().unwrap_or_default().eq_ignore_ascii_case("External") {
                    is_external = true;
                }
            }
            _ => {}
        }
    }
    if is_external || target.is_empty() {
        return true;
    }
    let resolved = resolve_rel_target(owner, &target).to_ascii_lowercase();
    existing_lower.contains(&resolved)
}
