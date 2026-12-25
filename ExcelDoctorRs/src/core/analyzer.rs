use std::collections::HashMap;
use std::fs;
use std::path::Path;
use quick_xml::events::Event;
use quick_xml::Reader;

use crate::core::image_compressor::inspect_dimensions_fast;
use crate::core::models::*;
use crate::core::ooxml_utils::*;

pub fn analyze_excel_file(file_path: &str) -> Result<FileAnalysis, String> {
    let path = Path::new(file_path);
    if !path.exists() {
        return Err(format!("Không tìm thấy file: {}", file_path));
    }

    // Single sequential read into RAM (blazing fast even on LAN/SMB shares like X:\)
    let raw_bytes = fs::read(path).map_err(|e| format!("Không thể đọc file: {}", e))?;
    let file_size_bytes = raw_bytes.len() as u64;
    let file_name = path
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("workbook.xlsx")
        .to_string();

    let (order, entries) = read_zip_to_map(&raw_bytes)?;
    let entry_count = order.len();
    let mut uncompressed_size_bytes: u64 = 0;

    let mut media_bytes = 0u64;
    let mut worksheet_bytes = 0u64;
    let mut shared_strings_bytes = 0u64;
    let mut styles_bytes = 0u64;
    let mut drawings_vml_bytes = 0u64;
    let mut ole_bytes = 0u64;
    let mut ole_count = 0usize;
    let mut custom_xml_bytes = 0u64;
    let mut custom_xml_count = 0usize;
    let mut printer_bytes = 0u64;
    let mut printer_count = 0usize;
    let mut other_bytes = 0u64;

    let mut images: Vec<ImageInfo> = Vec::new();

    for name in &order {
        let data = match entries.get(name) {
            Some(d) => d,
            None => continue,
        };
        let sz = data.len() as u64;
        uncompressed_size_bytes += sz;
        let low = name.to_ascii_lowercase();

        if low.starts_with("xl/media/") {
            media_bytes += sz;
            let (w, h) = inspect_dimensions_fast(data);
            let short = name.rsplit('/').next().unwrap_or(name).to_string();
            images.push(ImageInfo {
                path: name.clone(),
                name: short,
                size_bytes: sz,
                width: w,
                height: h,
            });
        } else if low.starts_with("xl/worksheets/sheet") && low.ends_with(".xml") {
            worksheet_bytes += sz;
        } else if low == "xl/sharedstrings.xml" {
            shared_strings_bytes += sz;
        } else if low == "xl/styles.xml" {
            styles_bytes += sz;
        } else if low.starts_with("xl/drawings/") {
            drawings_vml_bytes += sz;
        } else if low.starts_with("xl/embeddings/") || low.starts_with("xl/activex/") {
            ole_bytes += sz;
            if low.starts_with("xl/embeddings/") {
                ole_count += 1;
            }
        } else if low.starts_with("customxml/") {
            custom_xml_bytes += sz;
            if low.ends_with(".xml") && !low.contains("/_rels/") {
                custom_xml_count += 1;
            }
        } else if low.starts_with("xl/printersettings/") {
            printer_bytes += sz;
            printer_count += 1;
        } else {
            other_bytes += sz;
        }
    }

    images.sort_by(|a, b| b.size_bytes.cmp(&a.size_bytes));

    // Parse styles.xml counts
    let (cell_xfs_count, cell_styles_count) = entries
        .get("xl/styles.xml")
        .map(|b| parse_styles_counts(b))
        .unwrap_or((0, 0));

    // Parse sharedStrings.xml count
    let shared_strings_count = entries
        .get("xl/sharedStrings.xml")
        .map(|b| count_shared_strings(b))
        .unwrap_or(0);

    // Parse workbook.xml (sheets + definedNames) & workbook.xml.rels
    let wb_rels = entries
        .get("xl/_rels/workbook.xml.rels")
        .map(|b| parse_rels(b))
        .unwrap_or_default();
    let rel_map: HashMap<String, String> = wb_rels
        .into_iter()
        .map(|r| (r.id, resolve_rel_target("xl/workbook.xml", &r.target)))
        .collect();

    let (wb_sheets, defined_names_count, broken_names_count) = entries
        .get("xl/workbook.xml")
        .map(|b| parse_workbook_info(b, &rel_map))
        .unwrap_or_default();

    // Analyze each worksheet + its drawing/VML/comments
    let mut sheets = Vec::with_capacity(wb_sheets.len());
    let mut total_shapes = 0usize;
    let mut total_phantom_shapes = 0usize;
    let mut total_controls = 0usize;
    let mut total_excess_cells = 0usize;
    let mut total_comments = 0usize;
    let mut hidden_sheets_count = 0usize;

    for (sheet_name, zip_path, hidden_state) in wb_sheets {
        if !hidden_state.is_empty() {
            hidden_sheets_count += 1;
        }
        let xml_bytes = entries.get(&zip_path).map(|v| v.as_slice()).unwrap_or(&[]);
        let ws_stats = analyze_worksheet_streaming(xml_bytes);

        // Inspect sheet rels for drawings, vmlDrawings, comments, controls
        let s_rels_path = rels_path_for(&zip_path);
        let s_rels = entries
            .get(&s_rels_path)
            .map(|b| parse_rels(b))
            .unwrap_or_default();

        let mut shapes_count = 0usize;
        let mut phantom_shapes_count = 0usize;
        let mut controls_count = ws_stats.controls_count;
        let mut comments_count = 0usize;

        for r in &s_rels {
            let target = resolve_rel_target(&zip_path, &r.target);
            let rtype_low = r.rel_type.to_ascii_lowercase();
            if rtype_low.ends_with("/drawing") {
                if let Some(d_bytes) = entries.get(&target) {
                    let (sh, ph) = analyze_drawing_xml(d_bytes);
                    shapes_count += sh;
                    phantom_shapes_count += ph;
                }
            } else if rtype_low.ends_with("/vmldrawing") {
                if let Some(v_bytes) = entries.get(&target) {
                    let v_ctrl = count_vml_controls(v_bytes);
                    controls_count += v_ctrl;
                }
            } else if rtype_low.ends_with("/comments") || rtype_low.contains("threadedcomments") {
                if let Some(c_bytes) = entries.get(&target) {
                    comments_count += count_comments_xml(c_bytes);
                }
            } else if rtype_low.contains("control") {
                controls_count += 1;
            }
        }

        total_shapes += shapes_count;
        total_phantom_shapes += phantom_shapes_count;
        total_controls += controls_count;
        total_excess_cells += ws_stats.excess_blank_cells;
        total_comments += comments_count;

        sheets.push(SheetAnalysis {
            name: sheet_name,
            zip_path,
            hidden_state,
            xml_size_bytes: xml_bytes.len() as u64,
            used_rows: ws_stats.used_rows,
            used_cols: ws_stats.used_cols,
            data_rows: ws_stats.data_rows,
            data_cols: ws_stats.data_cols,
            excess_blank_cells: ws_stats.excess_blank_cells,
            excess_blank_rows: ws_stats.excess_blank_rows,
            shapes_count,
            phantom_shapes_count,
            controls_count,
            comments_count,
        });
    }

    // Build size breakdown (sorted largest first)
    let denom = uncompressed_size_bytes.max(1) as f64;
    let raw_cats = [
        ("media", media_bytes, "#2563EB"),
        ("sheets", worksheet_bytes, "#10B981"),
        ("ole", ole_bytes, "#DC2626"),
        ("drawings", drawings_vml_bytes, "#F59E0B"),
        ("styles", styles_bytes, "#7C3AED"),
        ("strings", shared_strings_bytes, "#0891B2"),
        ("printer", printer_bytes, "#6366F1"),
        ("customxml", custom_xml_bytes, "#EC4899"),
        ("other", other_bytes, "#64748B"),
    ];
    let mut breakdown: Vec<BreakdownItem> = raw_cats
        .into_iter()
        .filter(|(_, sz, _)| *sz > 0)
        .map(|(k, sz, col)| BreakdownItem {
            category_key: k.to_string(),
            size_bytes: sz,
            pct: (sz as f64 / denom) * 100.0,
            color_hex: col.to_string(),
        })
        .collect();
    breakdown.sort_by(|a, b| b.size_bytes.cmp(&a.size_bytes));
    breakdown.truncate(6);

    // Smart preset recommendation
    let recommended_preset = if media_bytes > 5 * 1024 * 1024
        || ole_bytes > 2 * 1024 * 1024
        || total_shapes > 100
        || total_phantom_shapes > 50
    {
        SmartPreset::MaxShrink
    } else if media_bytes > 400 * 1024 || total_excess_cells > 5_000 || cell_xfs_count > 300 {
        SmartPreset::Balanced
    } else {
        SmartPreset::Safe
    };

    Ok(FileAnalysis {
        file_path: file_path.to_string(),
        file_name,
        file_size_bytes,
        uncompressed_size_bytes,
        entry_count,
        sheets,
        images,
        media_bytes,
        worksheet_bytes,
        shared_strings_bytes,
        shared_strings_count,
        styles_bytes,
        cell_xfs_count,
        cell_styles_count,
        drawings_vml_bytes,
        ole_bytes,
        ole_count,
        custom_xml_bytes,
        custom_xml_count,
        printer_bytes,
        printer_count,
        other_bytes,
        defined_names_count,
        broken_names_count,
        total_shapes,
        total_phantom_shapes,
        total_controls,
        total_excess_cells,
        total_comments,
        hidden_sheets_count,
        recommended_preset,
        breakdown,
    })
}

fn parse_styles_counts(xml: &[u8]) -> (usize, usize) {
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut in_cell_xfs = false;
    let mut in_cell_styles = false;
    let mut xfs = 0usize;
    let mut styles = 0usize;
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let n = local_name(e.name().into_inner());
                if n == b"cellXfs" {
                    in_cell_xfs = true;
                } else if n == b"cellStyles" {
                    in_cell_styles = true;
                } else if in_cell_xfs && n == b"xf" {
                    xfs += 1;
                } else if in_cell_styles && n == b"cellStyle" {
                    styles += 1;
                }
            }
            Ok(Event::Empty(e)) => {
                let n = local_name(e.name().into_inner());
                if in_cell_xfs && n == b"xf" {
                    xfs += 1;
                } else if in_cell_styles && n == b"cellStyle" {
                    styles += 1;
                }
            }
            Ok(Event::End(e)) => {
                let n = local_name(e.name().into_inner());
                if n == b"cellXfs" {
                    in_cell_xfs = false;
                } else if n == b"cellStyles" {
                    in_cell_styles = false;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    (xfs, styles)
}

fn count_shared_strings(xml: &[u8]) -> usize {
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut count = 0usize;
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                if local_name(e.name().into_inner()) == b"si" {
                    count += 1;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    count
}

fn parse_workbook_info(
    xml: &[u8],
    rel_map: &HashMap<String, String>,
) -> (Vec<(String, String, String)>, usize, usize) {
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut sheets = Vec::new();
    let mut defined_names = 0usize;
    let mut broken_names = 0usize;
    let mut in_def_name = false;
    let mut def_text = String::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let n = local_name(e.name().into_inner());
                if n == b"sheet" {
                    extract_sheet_attrs(&e, rel_map, &mut sheets);
                } else if n == b"definedName" {
                    defined_names += 1;
                    in_def_name = true;
                    def_text.clear();
                }
            }
            Ok(Event::Empty(e)) => {
                let n = local_name(e.name().into_inner());
                if n == b"sheet" {
                    extract_sheet_attrs(&e, rel_map, &mut sheets);
                } else if n == b"definedName" {
                    defined_names += 1;
                }
            }
            Ok(Event::Text(t)) if in_def_name => {
                if let Ok(s) = t.unescape() {
                    def_text.push_str(&s);
                }
            }
            Ok(Event::End(e)) => {
                if local_name(e.name().into_inner()) == b"definedName" && in_def_name {
                    in_def_name = false;
                    if def_text.contains("#REF!") || def_text.trim().is_empty() {
                        broken_names += 1;
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    (sheets, defined_names, broken_names)
}

fn extract_sheet_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    rel_map: &HashMap<String, String>,
    out: &mut Vec<(String, String, String)>,
) {
    let mut name = String::new();
    let mut rid = String::new();
    let mut state = String::new();
    for attr in e.attributes().flatten() {
        let k = local_name(attr.key.as_ref());
        let v = attr.unescape_value().unwrap_or_default().to_string();
        match k {
            b"name" => name = v,
            b"id" => rid = v,
            b"state" => {
                if v != "visible" {
                    state = v;
                }
            }
            _ => {}
        }
    }
    if let Some(target) = rel_map.get(&rid) {
        out.push((name, target.clone(), state));
    }
}

struct WsStats {
    used_rows: u32,
    used_cols: u32,
    data_rows: u32,
    data_cols: u32,
    excess_blank_cells: usize,
    excess_blank_rows: usize,
    controls_count: usize,
}

fn analyze_worksheet_streaming(xml: &[u8]) -> WsStats {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::with_capacity(1024);

    let mut dim_rows = 0u32;
    let mut dim_cols = 0u32;
    let mut max_any_row = 0u32;
    let mut max_any_col = 0u32;
    let mut max_data_row = 0u32;
    let mut max_data_col = 0u32;

    let mut cur_row_num = 0u32;
    let mut row_cells_total = 0usize;
    let mut row_has_data = false;

    let mut cell_col = 0u32;
    let mut in_cell = false;
    let mut cell_has_value = false;

    // Collect per-row cell counts to accurately count excess blank cells beyond data_rows/data_cols
    let mut row_summaries: Vec<(u32, usize, bool)> = Vec::new();
    let mut empty_cells_beyond_col_samples = 0usize;
    let mut controls_count = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let n = local_name(e.name().into_inner());
                match n {
                    b"dimension" => {
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"ref" {
                                if let Some((_, _, r2, c2)) =
                                    parse_range_ref(&attr.unescape_value().unwrap_or_default())
                                {
                                    dim_rows = r2;
                                    dim_cols = c2;
                                }
                            }
                        }
                    }
                    b"row" => {
                        cur_row_num += 1;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Ok(r) = attr.unescape_value().unwrap_or_default().parse::<u32>() {
                                    cur_row_num = r;
                                }
                            }
                        }
                        if cur_row_num > max_any_row {
                            max_any_row = cur_row_num;
                        }
                        row_cells_total = 0;
                        row_has_data = false;
                    }
                    b"c" => {
                        in_cell = true;
                        cell_has_value = false;
                        cell_col = 0;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Some((r, c)) =
                                    parse_cell_ref(&attr.unescape_value().unwrap_or_default())
                                {
                                    cell_col = c;
                                    if r > max_any_row {
                                        max_any_row = r;
                                    }
                                    if c > max_any_col {
                                        max_any_col = c;
                                    }
                                }
                            }
                        }
                        row_cells_total += 1;
                    }
                    b"v" | b"f" | b"is" if in_cell => {
                        cell_has_value = true;
                    }
                    b"control" => controls_count += 1,
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                let n = local_name(e.name().into_inner());
                match n {
                    b"dimension" => {
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"ref" {
                                if let Some((_, _, r2, c2)) =
                                    parse_range_ref(&attr.unescape_value().unwrap_or_default())
                                {
                                    dim_rows = r2;
                                    dim_cols = c2;
                                }
                            }
                        }
                    }
                    b"row" => {
                        cur_row_num += 1;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Ok(r) = attr.unescape_value().unwrap_or_default().parse::<u32>() {
                                    cur_row_num = r;
                                }
                            }
                        }
                        if cur_row_num > max_any_row {
                            max_any_row = cur_row_num;
                        }
                        row_summaries.push((cur_row_num, 0, false));
                    }
                    b"c" => {
                        // Empty formatted cell <c r="Z100" s="5"/>
                        row_cells_total += 1;
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"r" {
                                if let Some((r, c)) =
                                    parse_cell_ref(&attr.unescape_value().unwrap_or_default())
                                {
                                    if r > max_any_row {
                                        max_any_row = r;
                                    }
                                    if c > max_any_col {
                                        max_any_col = c;
                                    }
                                }
                            }
                        }
                    }
                    b"control" => controls_count += 1,
                    _ => {}
                }
            }
            Ok(Event::End(e)) => {
                let n = local_name(e.name().into_inner());
                if n == b"c" && in_cell {
                    in_cell = false;
                    if cell_has_value {
                        row_has_data = true;
                        if cur_row_num > max_data_row {
                            max_data_row = cur_row_num;
                        }
                        if cell_col > max_data_col {
                            max_data_col = cell_col;
                        }
                    } else if cell_col > max_data_col {
                        empty_cells_beyond_col_samples += 1;
                    }
                } else if n == b"row" {
                    row_summaries.push((cur_row_num, row_cells_total, row_has_data));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    let mut excess_blank_rows = 0usize;
    let mut excess_blank_cells = 0usize;
    for (rnum, cells, has_data) in row_summaries {
        if rnum > max_data_row && !has_data {
            excess_blank_rows += 1;
            excess_blank_cells += cells;
        }
    }
    if excess_blank_cells == 0 {
        excess_blank_cells = empty_cells_beyond_col_samples;
    }

    WsStats {
        used_rows: max_any_row.max(dim_rows),
        used_cols: max_any_col.max(dim_cols),
        data_rows: max_data_row,
        data_cols: max_data_col,
        excess_blank_cells,
        excess_blank_rows,
        controls_count,
    }
}

fn analyze_drawing_xml(xml: &[u8]) -> (usize, usize) {
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut shapes = 0usize;
    let mut phantoms = 0usize;

    let mut in_anchor = false;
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
    let mut section = 0u8; // 1=from, 2=to
    let mut cur_tag = Vec::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let n = local_name(e.name().into_inner()).to_vec();
                match n.as_slice() {
                    b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor" => {
                        in_anchor = true;
                        has_shape = false;
                        has_pic_or_chart = false;
                        is_hidden = false;
                        from_col = -1;
                        from_row = -1;
                        from_col_off = 0;
                        from_row_off = 0;
                        to_col = -1;
                        to_row = -1;
                        to_col_off = 0;
                        to_row_off = 0;
                        ext_cx = -1;
                        ext_cy = -1;
                        section = 0;
                    }
                    b"from" if in_anchor => section = 1,
                    b"to" if in_anchor => section = 2,
                    b"sp" | b"cxnSp" | b"grpSp" if in_anchor => has_shape = true,
                    b"pic" | b"graphicFrame" if in_anchor => has_pic_or_chart = true,
                    b"cNvPr" if in_anchor => {
                        for attr in e.attributes().flatten() {
                            if local_name(attr.key.as_ref()) == b"hidden" {
                                let v = attr.unescape_value().unwrap_or_default();
                                if v == "1" || v.eq_ignore_ascii_case("true") {
                                    is_hidden = true;
                                }
                            }
                        }
                    }
                    b"ext" if in_anchor => {
                        for attr in e.attributes().flatten() {
                            let k = local_name(attr.key.as_ref());
                            if k == b"cx" {
                                ext_cx = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1);
                            } else if k == b"cy" {
                                ext_cy = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1);
                            }
                        }
                    }
                    _ => {}
                }
                cur_tag = n;
            }
            Ok(Event::Empty(e)) if in_anchor => {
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
                        let k = local_name(attr.key.as_ref());
                        if k == b"cx" {
                            ext_cx = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1);
                        } else if k == b"cy" {
                            ext_cy = attr.unescape_value().unwrap_or_default().parse().unwrap_or(-1);
                        }
                    }
                }
            }
            Ok(Event::Text(t)) if in_anchor && section > 0 => {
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
            Ok(Event::End(e)) => {
                let n = local_name(e.name().into_inner());
                if n == b"from" || n == b"to" {
                    section = 0;
                } else if matches!(n, b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor") && in_anchor {
                    in_anchor = false;
                    if has_shape && !has_pic_or_chart {
                        shapes += 1;
                        let zero_two_cell = from_col >= 0
                            && to_col >= 0
                            && from_col == to_col
                            && from_row == to_row
                            && from_col_off == to_col_off
                            && from_row_off == to_row_off;
                        let zero_ext = ext_cx == 0 || ext_cy == 0;
                        if is_hidden || zero_two_cell || zero_ext {
                            phantoms += 1;
                        }
                    }
                }
                cur_tag.clear();
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    (shapes, phantoms)
}

fn count_vml_controls(vml: &[u8]) -> usize {
    let text = String::from_utf8_lossy(vml);
    let mut count = 0usize;
    for chunk in text.split("ObjectType=\"") .skip(1) {
        if let Some(end) = chunk.find('"') {
            let ot = &chunk[..end];
            if !ot.eq_ignore_ascii_case("Note") {
                count += 1;
            }
        }
    }
    count
}

fn count_comments_xml(xml: &[u8]) -> usize {
    let mut reader = Reader::from_reader(xml);
    let mut buf = Vec::with_capacity(512);
    let mut count = 0usize;
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                let n = local_name(e.name().into_inner());
                if n == b"comment" || n == b"threadedComment" {
                    count += 1;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    count
}
