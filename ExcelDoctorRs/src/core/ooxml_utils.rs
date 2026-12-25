use std::collections::HashMap;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};
use quick_xml::events::Event;
use quick_xml::Reader;
use zip::ZipArchive;

pub const OLE2_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

#[derive(Debug, Clone)]
pub struct RelEntry {
    pub id: String,
    pub rel_type: String,
    pub target: String,
    pub target_mode: String,
}

pub fn is_ole2_encrypted(bytes: &[u8]) -> bool {
    bytes.len() >= 8 && bytes[..8] == OLE2_MAGIC
}

pub fn format_size(bytes: u64) -> String {
    if bytes < 1024 {
        format!("{} B", bytes)
    } else if bytes < 1024 * 1024 {
        format!("{:.2} KB", bytes as f64 / 1024.0)
    } else if bytes < 1024 * 1024 * 1024 {
        format!("{:.2} MB", bytes as f64 / (1024.0 * 1024.0))
    } else {
        format!("{:.2} GB", bytes as f64 / (1024.0 * 1024.0 * 1024.0))
    }
}

pub fn format_number(n: usize) -> String {
    let s = n.to_string();
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len() + s.len() / 3);
    for (i, &b) in bytes.iter().enumerate() {
        if i > 0 && (bytes.len() - i) % 3 == 0 {
            out.push(',');
        }
        out.push(b as char);
    }
    out
}

pub fn normalize_zip_path(p: &str) -> String {
    let clean = p.replace('\\', "/");
    let trimmed = clean.trim_start_matches('/');
    let mut parts: Vec<&str> = Vec::new();
    for seg in trimmed.split('/') {
        if seg.is_empty() || seg == "." {
            continue;
        }
        if seg == ".." {
            parts.pop();
        } else {
            parts.push(seg);
        }
    }
    parts.join("/")
}

pub fn resolve_rel_target(base_part: &str, target: &str) -> String {
    let t = target.replace('\\', "/");
    if let Some(stripped) = t.strip_prefix('/') {
        return normalize_zip_path(stripped);
    }
    let norm_base = normalize_zip_path(base_part);
    let dir = match norm_base.rfind('/') {
        Some(idx) => &norm_base[..idx],
        None => "",
    };
    if dir.is_empty() {
        normalize_zip_path(&t)
    } else {
        normalize_zip_path(&format!("{}/{}", dir, t))
    }
}

pub fn rels_path_for(part_path: &str) -> String {
    let norm = normalize_zip_path(part_path);
    match norm.rfind('/') {
        Some(idx) => format!("{}/_rels/{}.rels", &norm[..idx], &norm[idx + 1..]),
        None => format!("_rels/{}.rels", norm),
    }
}

pub fn local_name(name: &[u8]) -> &[u8] {
    match name.iter().rposition(|&b| b == b':') {
        Some(i) => &name[i + 1..],
        None => name,
    }
}

pub fn col_letters_to_index(letters: &str) -> u32 {
    let mut col: u32 = 0;
    for b in letters.bytes() {
        let up = b.to_ascii_uppercase();
        if up.is_ascii_uppercase() {
            col = col.saturating_mul(26).saturating_add((up - b'A' + 1) as u32);
        } else {
            break;
        }
    }
    col
}

pub fn col_index_to_letters(mut col: u32) -> String {
    if col == 0 {
        return "A".to_string();
    }
    let mut chars = Vec::new();
    while col > 0 {
        let rem = (col - 1) % 26;
        chars.push((b'A' + rem as u8) as char);
        col = (col - 1) / 26;
    }
    chars.reverse();
    chars.into_iter().collect()
}

pub fn parse_cell_ref(cell_ref: &str) -> Option<(u32, u32)> {
    let s = cell_ref.trim().trim_start_matches('$');
    let mut col: u32 = 0;
    let mut row: u32 = 0;
    let mut in_row = false;
    for b in s.bytes() {
        if b == b'$' {
            continue;
        }
        if !in_row && b.is_ascii_alphabetic() {
            let up = b.to_ascii_uppercase();
            col = col.saturating_mul(26).saturating_add((up - b'A' + 1) as u32);
        } else if b.is_ascii_digit() {
            in_row = true;
            row = row.saturating_mul(10).saturating_add((b - b'0') as u32);
        } else {
            break;
        }
    }
    if row > 0 && col > 0 {
        Some((row, col))
    } else {
        None
    }
}

pub fn parse_range_ref(range: &str) -> Option<(u32, u32, u32, u32)> {
    let parts: Vec<&str> = range.split(':').collect();
    let (r1, c1) = parse_cell_ref(parts[0])?;
    if parts.len() >= 2 {
        let (r2, c2) = parse_cell_ref(parts[1])?;
        Some((r1, c1, r2, c2))
    } else {
        Some((r1, c1, r1, c1))
    }
}

pub fn parse_rels(xml: &[u8]) -> Vec<RelEntry> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::with_capacity(512);
    let mut out = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                if local_name(e.name().as_ref()) == b"Relationship" {
                    let mut id = String::new();
                    let mut rel_type = String::new();
                    let mut target = String::new();
                    let mut target_mode = String::new();
                    for attr in e.attributes().flatten() {
                        let k = local_name(attr.key.as_ref());
                        let v = attr.unescape_value().unwrap_or_default().to_string();
                        match k {
                            b"Id" => id = v,
                            b"Type" => rel_type = v,
                            b"Target" => target = v,
                            b"TargetMode" => target_mode = v,
                            _ => {}
                        }
                    }
                    if !id.is_empty() {
                        out.push(RelEntry {
                            id,
                            rel_type,
                            target,
                            target_mode,
                        });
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

pub fn read_zip_to_map(
    file_bytes: &[u8],
) -> Result<(Vec<String>, HashMap<String, Vec<u8>>), String> {
    if is_ole2_encrypted(file_bytes) {
        return Err("File Excel đang bị mã hóa / đặt mật khẩu mở file (định dạng OLE2). Vui lòng mở bằng Excel, gỡ mật khẩu rồi thử lại.".to_string());
    }
    let cursor = Cursor::new(file_bytes);
    let mut archive = ZipArchive::new(cursor)
        .map_err(|e| format!("Không thể đọc file Excel (không phải định dạng .xlsx/.xlsm hợp lệ): {}", e))?;

    let mut order = Vec::with_capacity(archive.len());
    let mut map = HashMap::with_capacity(archive.len());
    for i in 0..archive.len() {
        let mut entry = archive
            .by_index(i)
            .map_err(|e| format!("Lỗi đọc mục ZIP #{}: {}", i, e))?;
        if entry.is_dir() {
            continue;
        }
        let name = normalize_zip_path(entry.name());
        let mut data = Vec::with_capacity(entry.size() as usize);
        entry
            .read_to_end(&mut data)
            .map_err(|e| format!("Lỗi giải nén '{}': {}", name, e))?;
        if !map.contains_key(&name) {
            order.push(name.clone());
        }
        map.insert(name, data);
    }
    Ok((order, map))
}

pub fn default_output_path(input: &str, suffix: &str) -> String {
    let p = Path::new(input);
    let dir = p.parent().unwrap_or_else(|| Path::new("."));
    let stem = p.file_stem().and_then(|s| s.to_str()).unwrap_or("output");
    let ext = p.extension().and_then(|s| s.to_str()).unwrap_or("xlsx");

    let first: PathBuf = dir.join(format!("{}{}.{}", stem, suffix, ext));
    if !first.exists() {
        return first.to_string_lossy().to_string();
    }
    for i in 2..=999 {
        let cand = dir.join(format!("{}{}_{}.{}", stem, suffix, i, ext));
        if !cand.exists() {
            return cand.to_string_lossy().to_string();
        }
    }
    first.to_string_lossy().to_string()
}

pub fn sanitize_filename(name: &str) -> String {
    let mut out = String::with_capacity(name.len());
    for ch in name.chars() {
        if matches!(ch, '\\' | '/' | ':' | '*' | '?' | '"' | '<' | '>' | '|') || ch.is_control() {
            out.push('_');
        } else {
            out.push(ch);
        }
    }
    let trimmed = out.trim().trim_matches('.');
    if trimmed.is_empty() {
        "Sheet".to_string()
    } else {
        trimmed.to_string()
    }
}

pub fn xml_escape_attr(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(ch),
        }
    }
    out
}

pub fn is_supported_excel_path(p: &Path) -> bool {
    let fname = p.file_name().and_then(|s| s.to_str()).unwrap_or("");
    if fname.starts_with("~$") {
        return false;
    }
    matches!(
        p.extension()
            .and_then(|s| s.to_str())
            .map(|s| s.to_ascii_lowercase())
            .as_deref(),
        Some("xlsx" | "xlsm" | "xltx" | "xltm")
    )
}
