use std::collections::{HashMap, HashSet};
use std::fs;
use std::io::Write;
use std::path::Path;

use quick_xml::events::{BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};

use crate::core::cleaner::{
    parse_workbook_sheets, strip_elements_from_xml, sync_rels_and_content_types, write_zip_from_map,
};
use crate::core::models::ToolResult;
use crate::core::ooxml_utils::*;

fn err_result(msg: String) -> ToolResult {
    ToolResult {
        success: false,
        error_message: msg,
        output_path: String::new(),
        summary: String::new(),
        logs: Vec::new(),
    }
}

// ---------------------------------------------------------------------------
// 1. SPLIT WORKBOOK BY SHEETS (Lossless — keeps 100% styles, media, charts)
// ---------------------------------------------------------------------------
pub fn split_workbook_by_sheets(input_path: &str, output_dir: &str) -> ToolResult {
    let raw = match fs::read(input_path) {
        Ok(b) => b,
        Err(e) => return err_result(format!("Không đọc được file: {}", e)),
    };
    let (order, entries) = match read_zip_to_map(&raw) {
        Ok(v) => v,
        Err(e) => return err_result(e),
    };

    let wb_rels = entries
        .get("xl/_rels/workbook.xml.rels")
        .map(|b| parse_rels(b))
        .unwrap_or_default();
    let rel_map: HashMap<String, String> = wb_rels
        .iter()
        .map(|r| (r.id.clone(), resolve_rel_target("xl/workbook.xml", &r.target)))
        .collect();
    let sheets = entries
        .get("xl/workbook.xml")
        .map(|b| parse_workbook_sheets(b, &rel_map))
        .unwrap_or_default();

    if sheets.is_empty() {
        return err_result("Không tìm thấy Worksheet nào trong file.".to_string());
    }

    if let Err(e) = fs::create_dir_all(output_dir) {
        return err_result(format!("Không tạo được thư mục đầu ra: {}", e));
    }

    let ext = Path::new(input_path)
        .extension()
        .and_then(|s| s.to_str())
        .unwrap_or("xlsx");
    let mut logs = Vec::new();
    let mut used_names = HashSet::new();

    for (idx, (sheet_name, keep_path)) in sheets.iter().enumerate() {
        let mut sub_entries = entries.clone();
        // Remove all other sheets & their rels
        for (j, (_, other_path)) in sheets.iter().enumerate() {
            if j != idx {
                sub_entries.remove(other_path);
                sub_entries.remove(&rels_path_for(other_path));
            }
        }
        sub_entries.remove("xl/calcChain.xml");

        // Keep only this sheet in xl/workbook.xml & clear activeTab/definedNames localSheetId
        if let Some(wb_xml) = sub_entries.get("xl/workbook.xml").cloned() {
            let new_wb = filter_workbook_to_single_sheet(&wb_xml, idx);
            sub_entries.insert("xl/workbook.xml".to_string(), new_wb);
        }

        // Prune drawings/comments/vml/media not referenced by the kept sheet
        prune_unreferenced_parts_for_sheet(&mut sub_entries, keep_path);
        sync_rels_and_content_types(&mut sub_entries);

        let base = sanitize_filename(sheet_name);
        let mut candidate = base.clone();
        let mut n = 2;
        while used_names.contains(&candidate.to_ascii_lowercase()) {
            candidate = format!("{}_{}", base, n);
            n += 1;
        }
        used_names.insert(candidate.to_ascii_lowercase());
        let out_file = Path::new(output_dir)
            .join(format!("{}.{}", candidate, ext))
            .to_string_lossy()
            .to_string();

        if let Err(e) = write_zip_from_map(&out_file, &order, &sub_entries) {
            return err_result(e);
        }
        let sz = fs::metadata(&out_file).map(|m| m.len()).unwrap_or(0);
        logs.push(format!("• {} → {}.{} ({})", sheet_name, candidate, ext, format_size(sz)));
    }

    ToolResult {
        success: true,
        error_message: String::new(),
        output_path: output_dir.to_string(),
        summary: format!("Đã tách thành công {} Sheet thành {} file riêng!", sheets.len(), sheets.len()),
        logs,
    }
}

fn filter_workbook_to_single_sheet(xml: &[u8], keep_idx: usize) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);
    let mut sheet_i = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"sheet" {
                    let cur = sheet_i;
                    sheet_i += 1;
                    if cur == keep_idx {
                        let ne = make_sheet_visible(&e);
                        let _ = writer.write_event(Event::Start(ne));
                    } else {
                        let mut sb = Vec::new();
                        while let Ok(ev2) = reader.read_event_into(&mut sb) {
                            if matches!(ev2, Event::End(_) | Event::Eof) {
                                break;
                            }
                            sb.clear();
                        }
                    }
                } else if ln == b"workbookView" {
                    let ne = strip_attr(&e, b"activeTab");
                    let _ = writer.write_event(Event::Start(ne));
                } else {
                    let _ = writer.write_event(Event::Start(e));
                }
            }
            Ok(Event::Empty(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"sheet" {
                    let cur = sheet_i;
                    sheet_i += 1;
                    if cur == keep_idx {
                        let ne = make_sheet_visible(&e);
                        let _ = writer.write_event(Event::Empty(ne));
                    }
                } else if ln == b"workbookView" {
                    let ne = strip_attr(&e, b"activeTab");
                    let _ = writer.write_event(Event::Empty(ne));
                } else {
                    let _ = writer.write_event(Event::Empty(e));
                }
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

fn make_sheet_visible<'a>(e: &BytesStart<'a>) -> BytesStart<'static> {
    strip_attr(e, b"state")
}

fn strip_attr<'a>(e: &BytesStart<'a>, attr_local: &[u8]) -> BytesStart<'static> {
    let name_str = String::from_utf8_lossy(e.name().into_inner()).into_owned();
    let mut ne = BytesStart::new(name_str);
    for attr in e.attributes().flatten() {
        if local_name(attr.key.as_ref()) == attr_local {
            continue;
        }
        let k = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let v = attr.unescape_value().unwrap_or_default().to_string();
        ne.push_attribute((k.as_str(), v.as_str()));
    }
    ne
}

fn prune_unreferenced_parts_for_sheet(entries: &mut HashMap<String, Vec<u8>>, keep_sheet: &str) {
    // BFS from keep_sheet + xl/workbook.xml to find reachable drawings/comments/vml/media/charts
    let mut reachable: HashSet<String> = HashSet::new();
    let mut queue: Vec<String> = vec![keep_sheet.to_string()];
    reachable.insert(keep_sheet.to_ascii_lowercase());

    while let Some(part) = queue.pop() {
        let rp = rels_path_for(&part);
        if let Some(rb) = entries.get(&rp) {
            for r in parse_rels(rb) {
                if !r.target_mode.eq_ignore_ascii_case("External") {
                    let t = resolve_rel_target(&part, &r.target);
                    if reachable.insert(t.to_ascii_lowercase()) {
                        queue.push(t);
                    }
                }
            }
        }
    }

    let to_remove: Vec<String> = entries
        .keys()
        .filter(|k| {
            let low = k.to_ascii_lowercase();
            (low.starts_with("xl/drawings/")
                || low.starts_with("xl/media/")
                || low.starts_with("xl/charts/")
                || low.starts_with("xl/comments")
                || low.starts_with("xl/threadedcomments/"))
                && !low.ends_with(".rels")
                && !reachable.contains(&low)
        })
        .cloned()
        .collect();
    for k in to_remove {
        entries.remove(&k);
    }
}

// ---------------------------------------------------------------------------
// 2. EXTRACT MEDIA & OLE EMBEDDINGS
// ---------------------------------------------------------------------------
pub fn extract_media_and_embeddings(input_path: &str, output_dir: &str) -> ToolResult {
    let raw = match fs::read(input_path) {
        Ok(b) => b,
        Err(e) => return err_result(format!("Không đọc được file: {}", e)),
    };
    let (order, entries) = match read_zip_to_map(&raw) {
        Ok(v) => v,
        Err(e) => return err_result(e),
    };

    let mut media_cnt = 0usize;
    let mut ole_cnt = 0usize;
    let mut logs = Vec::new();

    for name in &order {
        let low = name.to_ascii_lowercase();
        let subdir = if low.starts_with("xl/media/") {
            "images"
        } else if low.starts_with("xl/embeddings/") {
            "embeddings"
        } else {
            continue;
        };
        let data = match entries.get(name) {
            Some(d) => d,
            None => continue,
        };
        let folder = Path::new(output_dir).join(subdir);
        if let Err(e) = fs::create_dir_all(&folder) {
            return err_result(format!("Không tạo được thư mục '{}': {}", folder.display(), e));
        }
        let fname = name.rsplit('/').next().unwrap_or("item.bin");
        let dest = folder.join(fname);
        if let Err(e) = fs::write(&dest, data) {
            return err_result(format!("Lỗi lưu '{}': {}", dest.display(), e));
        }
        if subdir == "images" {
            media_cnt += 1;
        } else {
            ole_cnt += 1;
        }
        logs.push(format!("• {}/{} ({})", subdir, fname, format_size(data.len() as u64)));
    }

    if media_cnt == 0 && ole_cnt == 0 {
        return ToolResult {
            success: true,
            error_message: String::new(),
            output_path: output_dir.to_string(),
            summary: "File Excel này không chứa hình ảnh (xl/media) hay file nhúng OLE nào.".to_string(),
            logs,
        };
    }

    ToolResult {
        success: true,
        error_message: String::new(),
        output_path: output_dir.to_string(),
        summary: format!("Đã trích xuất {} hình ảnh và {} file nhúng OLE!", media_cnt, ole_cnt),
        logs,
    }
}

// ---------------------------------------------------------------------------
// 3. UNHIDE ALL SHEETS (hidden & veryHidden)
// ---------------------------------------------------------------------------
pub fn unhide_all_sheets(input_path: &str, output_path: &str) -> ToolResult {
    let raw = match fs::read(input_path) {
        Ok(b) => b,
        Err(e) => return err_result(format!("Không đọc được file: {}", e)),
    };
    let (order, mut entries) = match read_zip_to_map(&raw) {
        Ok(v) => v,
        Err(e) => return err_result(e),
    };

    let wb = match entries.get("xl/workbook.xml").cloned() {
        Some(b) => b,
        None => return err_result("Thiếu xl/workbook.xml".to_string()),
    };

    let mut reader = Reader::from_reader(wb.as_slice());
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(wb.len()));
    let mut buf = Vec::with_capacity(512);
    let mut unhidden_names: Vec<String> = Vec::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if local_name(e.name().into_inner()) == b"sheet" => {
                let (ne, was_hidden) = unhide_sheet_el(&e);
                if let Some(n) = was_hidden {
                    unhidden_names.push(n);
                }
                let _ = writer.write_event(Event::Start(ne));
            }
            Ok(Event::Empty(e)) if local_name(e.name().into_inner()) == b"sheet" => {
                let (ne, was_hidden) = unhide_sheet_el(&e);
                if let Some(n) = was_hidden {
                    unhidden_names.push(n);
                }
                let _ = writer.write_event(Event::Empty(ne));
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                let _ = writer.write_event(ev);
            }
        }
        buf.clear();
    }

    entries.insert("xl/workbook.xml".to_string(), writer.into_inner());
    if let Err(e) = write_zip_from_map(output_path, &order, &entries) {
        return err_result(e);
    }

    let logs: Vec<String> = unhidden_names
        .iter()
        .map(|n| format!("• Đã hiện lại Sheet: {}", n))
        .collect();
    let summary = if unhidden_names.is_empty() {
        "Tất cả Sheet trong file đều đang hiển thị sẵn (không có Sheet ẩn).".to_string()
    } else {
        format!("Đã hiện lại toàn bộ {} Sheet bị ẩn (bao gồm veryHidden)!", unhidden_names.len())
    };

    ToolResult {
        success: true,
        error_message: String::new(),
        output_path: output_path.to_string(),
        summary,
        logs,
    }
}

fn unhide_sheet_el<'a>(e: &BytesStart<'a>) -> (BytesStart<'static>, Option<String>) {
    let mut name = String::new();
    let mut hidden_state = String::new();
    let tag = String::from_utf8_lossy(e.name().into_inner()).into_owned();
    let mut ne = BytesStart::new(tag);

    for attr in e.attributes().flatten() {
        let k = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let v = attr.unescape_value().unwrap_or_default().to_string();
        match local_name(attr.key.as_ref()) {
            b"name" => {
                name = v.clone();
                ne.push_attribute((k.as_str(), v.as_str()));
            }
            b"state" => {
                if !v.eq_ignore_ascii_case("visible") {
                    hidden_state = v;
                }
            }
            _ => ne.push_attribute((k.as_str(), v.as_str())),
        }
    }

    if hidden_state.is_empty() {
        (ne, None)
    } else {
        (ne, Some(format!("{} ({})", name, hidden_state)))
    }
}

// ---------------------------------------------------------------------------
// 4. CONVERT FORMULAS -> VALUES ONLY
// ---------------------------------------------------------------------------
pub fn convert_formulas_to_values(input_path: &str, output_path: &str) -> ToolResult {
    let raw = match fs::read(input_path) {
        Ok(b) => b,
        Err(e) => return err_result(format!("Không đọc được file: {}", e)),
    };
    let (order, mut entries) = match read_zip_to_map(&raw) {
        Ok(v) => v,
        Err(e) => return err_result(e),
    };

    let sheet_keys: Vec<String> = entries
        .keys()
        .filter(|k| {
            let low = k.to_ascii_lowercase();
            low.starts_with("xl/worksheets/sheet") && low.ends_with(".xml")
        })
        .cloned()
        .collect();

    let mut total_formulas = 0usize;
    for sk in &sheet_keys {
        if let Some(ws) = entries.get(sk).cloned() {
            let (new_ws, cnt) = strip_formula_tags(&ws);
            total_formulas += cnt;
            entries.insert(sk.clone(), new_ws);
        }
    }

    entries.remove("xl/calcChain.xml");
    let ext_keys: Vec<String> = entries
        .keys()
        .filter(|k| k.to_ascii_lowercase().starts_with("xl/externallinks/"))
        .cloned()
        .collect();
    for ek in ext_keys {
        entries.remove(&ek);
    }
    if let Some(wb) = entries.get("xl/workbook.xml").cloned() {
        entries.insert("xl/workbook.xml".to_string(), strip_elements_from_xml(&wb, &["externalReferences"]));
    }
    sync_rels_and_content_types(&mut entries);

    if let Err(e) = write_zip_from_map(output_path, &order, &entries) {
        return err_result(e);
    }

    ToolResult {
        success: true,
        error_message: String::new(),
        output_path: output_path.to_string(),
        summary: format!(
            "Đã chuyển {} công thức (<f>) sang Giá trị tĩnh (<v>) & gỡ externalLinks!",
            format_number(total_formulas)
        ),
        logs: vec![format!("• File đầu ra: {}", output_path)],
    }
}

fn strip_formula_tags(xml: &[u8]) -> (Vec<u8>, usize) {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);
    let mut skip_f = 0usize;
    let mut count = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                if skip_f > 0 {
                    skip_f += 1;
                } else if local_name(e.name().into_inner()) == b"f" {
                    skip_f = 1;
                    count += 1;
                } else {
                    let _ = writer.write_event(Event::Start(e));
                }
            }
            Ok(Event::Empty(e)) => {
                if skip_f == 0 {
                    if local_name(e.name().into_inner()) == b"f" {
                        count += 1;
                    } else {
                        let _ = writer.write_event(Event::Empty(e));
                    }
                }
            }
            Ok(Event::End(e)) => {
                if skip_f > 0 {
                    skip_f -= 1;
                } else {
                    let _ = writer.write_event(Event::End(e));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(ev) => {
                if skip_f == 0 {
                    let _ = writer.write_event(ev);
                }
            }
        }
        buf.clear();
    }
    (writer.into_inner(), count)
}

// ---------------------------------------------------------------------------
// 5. REMOVE ALL HYPERLINKS (keeps cell text intact)
// ---------------------------------------------------------------------------
pub fn remove_all_hyperlinks(input_path: &str, output_path: &str) -> ToolResult {
    let raw = match fs::read(input_path) {
        Ok(b) => b,
        Err(e) => return err_result(format!("Không đọc được file: {}", e)),
    };
    let (order, mut entries) = match read_zip_to_map(&raw) {
        Ok(v) => v,
        Err(e) => return err_result(e),
    };

    let sheet_keys: Vec<String> = entries
        .keys()
        .filter(|k| {
            let low = k.to_ascii_lowercase();
            low.starts_with("xl/worksheets/sheet") && low.ends_with(".xml")
        })
        .cloned()
        .collect();

    let mut total_hl = 0usize;
    for sk in &sheet_keys {
        if let Some(ws) = entries.get(sk).cloned() {
            let (new_ws, cnt) = strip_hyperlinks_xml(&ws);
            total_hl += cnt;
            entries.insert(sk.clone(), new_ws);
        }
        let rp = rels_path_for(sk);
        if let Some(rb) = entries.get(&rp).cloned() {
            let cleaned_rels = strip_hyperlink_rels(&rb);
            entries.insert(rp, cleaned_rels);
        }
    }

    if let Err(e) = write_zip_from_map(output_path, &order, &entries) {
        return err_result(e);
    }

    ToolResult {
        success: true,
        error_message: String::new(),
        output_path: output_path.to_string(),
        summary: format!(
            "Đã xóa toàn bộ {} siêu liên kết (Hyperlinks) — giữ nguyên 100% nội dung chữ!",
            format_number(total_hl)
        ),
        logs: vec![format!("• File đầu ra: {}", output_path)],
    }
}

fn strip_hyperlinks_xml(xml: &[u8]) -> (Vec<u8>, usize) {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);
    let mut skip_depth = 0usize;
    let mut count = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                if skip_depth > 0 {
                    if local_name(e.name().into_inner()) == b"hyperlink" {
                        count += 1;
                    }
                    skip_depth += 1;
                } else if local_name(e.name().into_inner()) == b"hyperlinks" {
                    skip_depth = 1;
                } else {
                    let _ = writer.write_event(Event::Start(e));
                }
            }
            Ok(Event::Empty(e)) => {
                if skip_depth > 0 {
                    if local_name(e.name().into_inner()) == b"hyperlink" {
                        count += 1;
                    }
                } else if local_name(e.name().into_inner()) != b"hyperlinks" {
                    let _ = writer.write_event(Event::Empty(e));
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
    (writer.into_inner(), count)
}

fn strip_hyperlink_rels(xml: &[u8]) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Empty(e)) if local_name(e.name().into_inner()) == b"Relationship" => {
                let is_hl = e.attributes().flatten().any(|a| {
                    local_name(a.key.as_ref()) == b"Type"
                        && a.unescape_value()
                            .unwrap_or_default()
                            .to_ascii_lowercase()
                            .ends_with("/hyperlink")
                });
                if !is_hl {
                    let _ = writer.write_event(Event::Empty(e));
                }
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

// ---------------------------------------------------------------------------
// 6. MERGE MULTIPLE WORKBOOKS INTO 1 .XLSX (Unified sharedStrings & Date fmt)
// ---------------------------------------------------------------------------
pub fn merge_workbooks(input_paths: &[String], output_path: &str) -> ToolResult {
    if input_paths.len() < 2 {
        return err_result("Cần chọn ít nhất 2 file Excel để gộp.".to_string());
    }

    let mut merged_strings: Vec<String> = Vec::new();
    let mut str_index: HashMap<String, usize> = HashMap::new();
    let mut merged_sheets: Vec<(String, Vec<u8>)> = Vec::new();
    let mut used_sheet_names: HashSet<String> = HashSet::new();
    let mut logs: Vec<String> = Vec::new();

    for path in input_paths {
        let raw = match fs::read(path) {
            Ok(b) => b,
            Err(e) => return err_result(format!("Không đọc được '{}': {}", path, e)),
        };
        let (_, entries) = match read_zip_to_map(&raw) {
            Ok(v) => v,
            Err(e) => return err_result(format!("{}: {}", path, e)),
        };

        let stem = Path::new(path)
            .file_stem()
            .and_then(|s| s.to_str())
            .unwrap_or("File");

        // Read source sharedStrings
        let src_strings = entries
            .get("xl/sharedStrings.xml")
            .map(|b| extract_shared_strings_plain(b))
            .unwrap_or_default();

        // Detect date style indices in source styles.xml so we preserve dates with style index 1
        let date_styles = entries
            .get("xl/styles.xml")
            .map(|b| detect_date_style_indices(b))
            .unwrap_or_default();

        let wb_rels = entries
            .get("xl/_rels/workbook.xml.rels")
            .map(|b| parse_rels(b))
            .unwrap_or_default();
        let rel_map: HashMap<String, String> = wb_rels
            .iter()
            .map(|r| (r.id.clone(), resolve_rel_target("xl/workbook.xml", &r.target)))
            .collect();
        let sheets = entries
            .get("xl/workbook.xml")
            .map(|b| parse_workbook_sheets(b, &rel_map))
            .unwrap_or_default();

        for (orig_name, sp) in sheets {
            let ws_bytes = match entries.get(&sp) {
                Some(b) => b,
                None => continue,
            };
            let unique_name = unique_excel_sheet_name(&orig_name, stem, &mut used_sheet_names);
            let rebuilt = rebuild_worksheet_for_merge(
                ws_bytes,
                &src_strings,
                &date_styles,
                &mut merged_strings,
                &mut str_index,
            );
            merged_sheets.push((unique_name.clone(), rebuilt));
            logs.push(format!("• [{}] {} → {}", stem, orig_name, unique_name));
        }
    }

    if merged_sheets.is_empty() {
        return err_result("Không có Sheet nào được tìm thấy để gộp.".to_string());
    }

    // Assemble clean, valid OOXML package
    let mut order: Vec<String> = Vec::new();
    let mut out_entries: HashMap<String, Vec<u8>> = HashMap::new();
    let mut add = |k: &str, v: Vec<u8>| {
        order.push(k.to_string());
        out_entries.insert(k.to_string(), v);
    };

    // [Content_Types].xml
    let mut ct = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
         <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
         <Default Extension=\"xml\" ContentType=\"application/xml\"/>\
         <Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\
         <Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\
         <Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>",
    );
    for i in 1..=merged_sheets.len() {
        ct.push_str(&format!(
            "<Override PartName=\"/xl/worksheets/sheet{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>",
            i
        ));
    }
    ct.push_str("</Types>");
    add("[Content_Types].xml", ct.into_bytes());

    // _rels/.rels
    add(
        "_rels/.rels",
        b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
          <Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\
          <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>\
          </Relationships>"
            .to_vec(),
    );

    // xl/workbook.xml & xl/_rels/workbook.xml.rels
    let mut wb = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\
         <sheets>",
    );
    let mut wb_rels = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
    );
    for (idx, (name, _)) in merged_sheets.iter().enumerate() {
        let sid = idx + 1;
        wb.push_str(&format!(
            "<sheet name=\"{}\" sheetId=\"{}\" r:id=\"rId{}\"/>",
            xml_escape_attr(name),
            sid,
            sid
        ));
        wb_rels.push_str(&format!(
            "<Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{}.xml\"/>",
            sid, sid
        ));
    }
    wb.push_str("</sheets></workbook>");
    let st_rid = merged_sheets.len() + 1;
    let ss_rid = merged_sheets.len() + 2;
    wb_rels.push_str(&format!(
        "<Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>\
         <Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>\
         </Relationships>",
        st_rid, ss_rid
    ));
    add("xl/workbook.xml", wb.into_bytes());
    add("xl/_rels/workbook.xml.rels", wb_rels.into_bytes());

    // Minimal clean xl/styles.xml with index 0 = General, index 1 = Date (numFmtId="14")
    add(
        "xl/styles.xml",
        b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
          <styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
          <fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>\
          <fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>\
          <borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>\
          <cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>\
          <cellXfs count=\"2\">\
          <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>\
          <xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>\
          </cellXfs>\
          <cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>\
          </styleSheet>"
            .to_vec(),
    );

    // Unified xl/sharedStrings.xml
    let mut sst = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{}\" uniqueCount=\"{}\">",
        merged_strings.len(),
        merged_strings.len()
    );
    for s in &merged_strings {
        sst.push_str("<si><t xml:space=\"preserve\">");
        sst.push_str(&xml_escape_attr(s));
        sst.push_str("</t></si>");
    }
    sst.push_str("</sst>");
    add("xl/sharedStrings.xml", sst.into_bytes());

    for (idx, (_, ws_data)) in merged_sheets.iter().enumerate() {
        add(&format!("xl/worksheets/sheet{}.xml", idx + 1), ws_data.clone());
    }

    if let Err(e) = write_zip_from_map(output_path, &order, &out_entries) {
        return err_result(e);
    }

    ToolResult {
        success: true,
        error_message: String::new(),
        output_path: output_path.to_string(),
        summary: format!(
            "Đã gộp {} file ({} Sheet) thành 1 file Excel thành công!",
            input_paths.len(),
            merged_sheets.len()
        ),
        logs,
    }
}

fn unique_excel_sheet_name(base: &str, file_stem: &str, used: &mut HashSet<String>) -> String {
    let clean: String = base
        .chars()
        .filter(|c| !matches!(c, '\\' | '/' | '*' | '?' | ':' | '[' | ']'))
        .take(31)
        .collect();
    let base_name = if clean.is_empty() { "Sheet".to_string() } else { clean };
    if used.insert(base_name.to_ascii_lowercase()) {
        return base_name;
    }
    let with_stem: String = format!("{}_{}", base_name, file_stem)
        .chars()
        .take(31)
        .collect();
    if used.insert(with_stem.to_ascii_lowercase()) {
        return with_stem;
    }
    for n in 2..=999 {
        let suffix = format!("_{}", n);
        let prefix: String = base_name.chars().take(31 - suffix.len()).collect();
        let cand = format!("{}{}", prefix, suffix);
        if used.insert(cand.to_ascii_lowercase()) {
            return cand;
        }
    }
    base_name
}

fn extract_shared_strings_plain(xml: &[u8]) -> Vec<String> {
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut out = Vec::new();
    let mut in_si = false;
    let mut in_t = false;
    let mut cur = String::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"si" {
                    in_si = true;
                    cur.clear();
                } else if ln == b"t" && in_si {
                    in_t = true;
                }
            }
            Ok(Event::Text(t)) if in_t => {
                if let Ok(s) = t.unescape() {
                    cur.push_str(&s);
                }
            }
            Ok(Event::End(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"t" {
                    in_t = false;
                } else if ln == b"si" && in_si {
                    in_si = false;
                    out.push(std::mem::take(&mut cur));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    out
}

fn detect_date_style_indices(xml: &[u8]) -> HashSet<usize> {
    let mut custom_date_fmts: HashSet<u32> = HashSet::new();
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut in_xfs = false;
    let mut xf_idx = 0usize;
    let mut date_styles = HashSet::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"numFmt" {
                    let mut id = 0u32;
                    let mut code = String::new();
                    for a in e.attributes().flatten() {
                        match local_name(a.key.as_ref()) {
                            b"numFmtId" => id = a.unescape_value().unwrap_or_default().parse().unwrap_or(0),
                            b"formatCode" => code = a.unescape_value().unwrap_or_default().to_ascii_lowercase(),
                            _ => {}
                        }
                    }
                    if id >= 164 && (code.contains("yy") || code.contains("dd") || code.contains("mm")) && !code.contains("red") {
                        custom_date_fmts.insert(id);
                    }
                } else if ln == b"cellXfs" {
                    in_xfs = true;
                } else if in_xfs && ln == b"xf" {
                    let mut nid = 0u32;
                    for a in e.attributes().flatten() {
                        if local_name(a.key.as_ref()) == b"numFmtId" {
                            nid = a.unescape_value().unwrap_or_default().parse().unwrap_or(0);
                        }
                    }
                    if (14..=22).contains(&nid) || (45..=47).contains(&nid) || custom_date_fmts.contains(&nid) {
                        date_styles.insert(xf_idx);
                    }
                    xf_idx += 1;
                }
            }
            Ok(Event::End(e)) if local_name(e.name().into_inner()) == b"cellXfs" => {
                in_xfs = false;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    date_styles
}

fn rebuild_worksheet_for_merge(
    xml: &[u8],
    src_strings: &[String],
    date_styles: &HashSet<usize>,
    merged_strings: &mut Vec<String>,
    str_index: &mut HashMap<String, usize>,
) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::with_capacity(512);

    let mut in_sheet_data = false;
    let mut in_shared_cell = false;
    let mut in_v = false;

    let _ = writer
        .get_mut()
        .write_all(b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let ln = local_name(e.name().into_inner());
                if ln == b"sheetData" {
                    in_sheet_data = true;
                    let _ = writer.write_event(Event::Start(BytesStart::new("sheetData")));
                } else if in_sheet_data {
                    if ln == b"row" {
                        let mut ne = BytesStart::new("row");
                        for a in e.attributes().flatten() {
                            if local_name(a.key.as_ref()) == b"r" {
                                ne.push_attribute(("r", a.unescape_value().unwrap_or_default().as_ref()));
                            }
                        }
                        let _ = writer.write_event(Event::Start(ne));
                    } else if ln == b"c" {
                        let mut cell_r = String::new();
                        let mut cell_t = String::new();
                        let mut cell_s = 0usize;
                        for a in e.attributes().flatten() {
                            match local_name(a.key.as_ref()) {
                                b"r" => cell_r = a.unescape_value().unwrap_or_default().to_string(),
                                b"t" => cell_t = a.unescape_value().unwrap_or_default().to_string(),
                                b"s" => cell_s = a.unescape_value().unwrap_or_default().parse().unwrap_or(0),
                                _ => {}
                            }
                        }
                        in_shared_cell = cell_t == "s";
                        let mut ne = BytesStart::new("c");
                        if !cell_r.is_empty() {
                            ne.push_attribute(("r", cell_r.as_str()));
                        }
                        if !cell_t.is_empty() {
                            ne.push_attribute(("t", cell_t.as_str()));
                        }
                        if date_styles.contains(&cell_s) {
                            ne.push_attribute(("s", "1"));
                        }
                        let _ = writer.write_event(Event::Start(ne));
                    } else if ln == b"v" {
                        in_v = true;
                        let _ = writer.write_event(Event::Start(BytesStart::new("v")));
                    } else if ln == b"f" || ln == b"is" || ln == b"t" {
                        let _ = writer.write_event(Event::Start(e));
                    }
                }
            }
            Ok(Event::Empty(e)) if in_sheet_data => {
                let ln = local_name(e.name().into_inner());
                if ln == b"row" || ln == b"c" {
                    // keep minimal ref
                    let mut ne = BytesStart::new(String::from_utf8_lossy(ln).into_owned());
                    for a in e.attributes().flatten() {
                        if local_name(a.key.as_ref()) == b"r" {
                            ne.push_attribute(("r", a.unescape_value().unwrap_or_default().as_ref()));
                        }
                    }
                    let _ = writer.write_event(Event::Empty(ne));
                }
            }
            Ok(Event::Text(t)) if in_sheet_data => {
                if in_v && in_shared_cell {
                    let s = t.unescape().unwrap_or_default();
                    let new_idx = if let Ok(old_i) = s.trim().parse::<usize>() {
                        let text_val = src_strings.get(old_i).cloned().unwrap_or_default();
                        if let Some(&existing) = str_index.get(&text_val) {
                            existing
                        } else {
                            let ni = merged_strings.len();
                            merged_strings.push(text_val.clone());
                            str_index.insert(text_val, ni);
                            ni
                        }
                    } else {
                        0
                    };
                    let ns = new_idx.to_string();
                    let _ = writer.write_event(Event::Text(BytesText::new(&ns)));
                } else {
                    let _ = writer.write_event(Event::Text(t));
                }
            }
            Ok(Event::End(e)) if in_sheet_data => {
                let ln = local_name(e.name().into_inner());
                if ln == b"v" {
                    in_v = false;
                    let _ = writer.write_event(Event::End(quick_xml::events::BytesEnd::new("v")));
                } else if ln == b"c" {
                    in_shared_cell = false;
                    let _ = writer.write_event(Event::End(quick_xml::events::BytesEnd::new("c")));
                } else if ln == b"row" {
                    let _ = writer.write_event(Event::End(quick_xml::events::BytesEnd::new("row")));
                } else if ln == b"sheetData" {
                    in_sheet_data = false;
                    let _ = writer.write_event(Event::End(quick_xml::events::BytesEnd::new("sheetData")));
                } else if ln == b"f" || ln == b"is" || ln == b"t" {
                    let _ = writer.write_event(Event::End(e));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    let mut out = writer.into_inner();
    if !out.windows(12).any(|w| w == b"</sheetData>") {
        out.extend_from_slice(b"<sheetData/>");
    }
    out.extend_from_slice(b"</worksheet>");
    out
}
