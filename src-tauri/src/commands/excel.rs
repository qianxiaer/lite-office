use crate::commands::common::{
    atomic_replace, check_existing_file, check_not_externally_modified, escape_csv_cell,
    extension_of, file_modified_ms, looks_like_formula_text, read_limited, run_blocking,
    sanitize_xml_text, validate_path_with_ext, validate_zip_package, TempFileGuard,
    MAX_CELL_TEXT_CHARS, MAX_CELLS_TOTAL, MAX_CSV_BYTES, MAX_FILE_BYTES, MAX_MERGES_PER_SHEET,
    MAX_SHEETS, MAX_XML_BYTES,
};
use crate::models::{
    CellBorderSide, CellBorders, CellEntry, CellStyle, MergeRange, SaveResult,
    SaveSpreadsheetRequest, SheetData, SheetPageSetup, SpreadsheetData,
};
use calamine::{open_workbook_auto, Data, Reader};
use encoding_rs::GB18030;
use quick_xml::events::Event as XmlEvent;
use quick_xml::reader::Reader as XmlReader;
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{BufReader, Read, Seek, SeekFrom, Write};
use std::path::Path;
use umya_spreadsheet::structs::{
    Border, BorderStyleValues, HorizontalAlignmentValues, OrientationValues, Style,
    VerticalAlignmentValues,
};
use umya_spreadsheet::{reader, writer, Spreadsheet};
use zip::ZipArchive;

const MAX_EDIT_ROWS: usize = 5000;
const MAX_EDIT_COLS: usize = 200;
const MAX_CSV_SCAN_ROWS: usize = 200_000;
const DEFAULT_COL_WIDTH_MDW: f64 = 7.0;
const MIN_COL_WIDTH_PX: f64 = 24.0;
const MAX_COL_WIDTH_PX: f64 = 1200.0;
const ROW_HEIGHT_PX_PER_PT: f64 = 96.0 / 72.0;
const DEFAULT_XLSX_COL_WIDTH_PX: f64 = 108.0;
const DEFAULT_CSV_COL_WIDTH_PX: f64 = 120.0;

fn normalize_hex_color(argb: &str) -> Option<String> {
    let trimmed = argb.trim().trim_start_matches('#');
    if trimmed.is_empty() || !trimmed.chars().all(|c| c.is_ascii_hexdigit()) {
        return None;
    }
    let hex = if trimmed.len() == 8 {
        &trimmed[2..]
    } else if trimmed.len() == 6 {
        trimmed
    } else {
        return None;
    };
    Some(format!("#{}", hex.to_ascii_uppercase()))
}

/// Strict #RGB / #RRGGBB / #AARRGGBB validation for incoming styles.
fn validate_color(value: &str, what: &str) -> Result<String, String> {
    let trimmed = value.trim();
    let hex = trimmed.strip_prefix('#').unwrap_or(trimmed);
    if !matches!(hex.len(), 3 | 6 | 8) || !hex.chars().all(|c| c.is_ascii_hexdigit()) {
        return Err(format!("{}颜色格式不合法: {}（应为 #RRGGBB）", what, value));
    }
    let expanded = if hex.len() == 3 {
        hex.chars().flat_map(|c| [c, c]).collect::<String>()
    } else if hex.len() == 8 {
        hex[2..].to_string()
    } else {
        hex.to_string()
    };
    Ok(format!("#{}", expanded.to_ascii_uppercase()))
}

fn to_argb(hex: &str) -> String {
    match validate_color(hex, "") {
        Ok(normalized) => format!("FF{}", &normalized[1..]),
        Err(_) => "FF000000".to_string(),
    }
}

fn col_index_to_letters(col: usize) -> String {
    let mut s = String::new();
    let mut n = col.saturating_add(1);
    while n > 0 {
        let rem = (n - 1) % 26;
        s.insert(0, (b'A' + rem as u8) as char);
        n = (n - 1) / 26;
    }
    s
}

fn letters_to_col_index(letters: &str) -> Option<usize> {
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    let mut col: usize = 0;
    for ch in letters.chars() {
        if !ch.is_ascii_alphabetic() {
            return None;
        }
        col = col
            .checked_mul(26)?
            .checked_add((ch.to_ascii_uppercase() as u8 - b'A' + 1) as usize)?;
        if col > 16_384 {
            return None; // Excel column limit XFD
        }
    }
    col.checked_sub(1)
}

fn parse_cell_coord(coord: &str) -> Option<(usize, usize)> {
    let s = coord.trim().trim_start_matches('$');
    let split = s.find(|c: char| c.is_ascii_digit())?;
    let col_part = s[..split].replace('$', "");
    let row_part = s[split..].replace('$', "");
    let col = letters_to_col_index(&col_part)?;
    let row = row_part.parse::<usize>().ok()?;
    if row == 0 || row > 1_048_576 {
        return None;
    }
    Some((row - 1, col))
}

fn parse_merge_range(range_str: &str) -> Option<MergeRange> {
    let mut parts = range_str.split(':');
    let start = parse_cell_coord(parts.next()?)?;
    let end = parse_cell_coord(parts.next()?)?;
    if parts.next().is_some() {
        return None;
    }
    Some(MergeRange {
        start_row: start.0.min(end.0),
        start_col: start.1.min(end.1),
        end_row: start.0.max(end.0),
        end_col: start.1.max(end.1),
    })
}

fn extract_file_name(path: &Path) -> String {
    path.file_name()
        .and_then(|n| n.to_str())
        .unwrap_or("未命名表格")
        .to_string()
}

fn blank_sheet(name: &str) -> SheetData {
    SheetData {
        name: name.to_string(),
        rows: 30,
        cols: 12,
        col_widths: vec![108.0; 12],
        row_heights: Vec::new(),
        cells: Vec::new(),
        merges: Vec::new(),
        print_area: None,
        page_setup: None,
        total_rows: 0,
        truncated: false,
        total_cols: 0,
        truncated_cols: false,
        cells_incomplete: false,
        merges_incomplete: false,
    }
}

fn split_top_level_commas(input: &str) -> Vec<String> {
    let mut parts = Vec::new();
    let mut cur = String::new();
    let mut in_quotes = false;
    let mut chars = input.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '\'' {
            in_quotes = !in_quotes;
            cur.push(ch);
            continue;
        }
        if ch == ',' && !in_quotes {
            let trimmed = cur.trim().to_string();
            if !trimmed.is_empty() {
                parts.push(trimmed);
            }
            cur.clear();
        } else {
            cur.push(ch);
        }
    }
    let trimmed = cur.trim().to_string();
    if !trimmed.is_empty() {
        parts.push(trimmed);
    }
    parts
}

fn unquote_sheet_prefix(raw: &str) -> String {
    let t = raw.trim();
    if t.starts_with('\'') && t.ends_with('\'') && t.len() >= 2 {
        t[1..t.len() - 1].replace("''", "'")
    } else {
        t.to_string()
    }
}

/// Parse `_xlnm.Print_Area` address (e.g. `'员工考核表'!$A$1:$G$19` or `$B$2`)
/// into a clamped `MergeRange` and a flag indicating multi-part union areas.
fn parse_print_area_address(
    addr: &str,
    sheet_name: &str,
    fallback_max_row: usize,
    fallback_max_col: usize,
) -> Option<(MergeRange, bool)> {
    let mut combined: Option<MergeRange> = None;
    let mut part_count = 0usize;

    for token in split_top_level_commas(addr) {
        let range_part = if let Some((prefix, rest)) = token.rsplit_once('!') {
            let parsed_sheet = unquote_sheet_prefix(prefix);
            if !parsed_sheet.eq_ignore_ascii_case(sheet_name.trim()) {
                continue;
            }
            rest.trim()
        } else {
            token.trim()
        };
        if range_part.is_empty() {
            continue;
        }

        let single_or_range: Option<MergeRange> = if let Some(r) = parse_merge_range(range_part) {
            Some(r)
        } else if let Some((r, c)) = parse_cell_coord(range_part) {
            Some(MergeRange {
                start_row: r,
                start_col: c,
                end_row: r,
                end_col: c,
            })
        } else if let Some((left, right)) = range_part.split_once(':') {
            let l = left.trim().replace('$', "");
            let r = right.trim().replace('$', "");
            if l.chars().all(|c| c.is_ascii_alphabetic()) && r.chars().all(|c| c.is_ascii_alphabetic()) {
                let c0 = letters_to_col_index(&l)?;
                let c1 = letters_to_col_index(&r)?;
                let end_r = fallback_max_row.clamp(1, MAX_EDIT_ROWS) - 1;
                Some(MergeRange {
                    start_row: 0,
                    start_col: c0.min(c1),
                    end_row: end_r,
                    end_col: c0.max(c1),
                })
            } else if l.chars().all(|c| c.is_ascii_digit()) && r.chars().all(|c| c.is_ascii_digit()) {
                let r0 = l.parse::<usize>().ok()?.checked_sub(1)?;
                let r1 = r.parse::<usize>().ok()?.checked_sub(1)?;
                let end_c = fallback_max_col.clamp(1, MAX_EDIT_COLS) - 1;
                Some(MergeRange {
                    start_row: r0.min(r1),
                    start_col: 0,
                    end_row: r0.max(r1),
                    end_col: end_c,
                })
            } else {
                None
            }
        } else {
            None
        };

        let Some(mut rng) = single_or_range else {
            continue;
        };
        if rng.start_row >= MAX_EDIT_ROWS || rng.start_col >= MAX_EDIT_COLS {
            continue;
        }
        rng.end_row = rng.end_row.min(MAX_EDIT_ROWS - 1);
        rng.end_col = rng.end_col.min(MAX_EDIT_COLS - 1);
        if rng.start_row > rng.end_row || rng.start_col > rng.end_col {
            continue;
        }
        part_count += 1;
        combined = Some(match combined {
            None => rng,
            Some(prev) => MergeRange {
                start_row: prev.start_row.min(rng.start_row),
                start_col: prev.start_col.min(rng.start_col),
                end_row: prev.end_row.max(rng.end_row),
                end_col: prev.end_col.max(rng.end_col),
            },
        });
    }

    combined.map(|r| (r, part_count > 1))
}

/// Howard Hinnant civil-from-days algorithm (days since 1970-01-01).
fn civil_from_days(z: i64) -> (i32, u32, u32) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = (yoe as i64) + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = (y + if m <= 2 { 1 } else { 0 }) as i32;
    (year, m as u32, d as u32)
}

/// Inverse of `civil_from_days`: days since 1970-01-01.
fn days_from_civil(y: i32, m: u32, d: u32) -> i64 {
    let y = y as i64 - if m <= 2 { 1 } else { 0 };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = (y - era * 400) as u64;
    let m = m as u64;
    let d = d as u64;
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe as i64 - 719_468
}

/// Extract first format section excluding quoted literals, escaped chars,
/// and bracket metadata (while preserving `[h]`/`[m]`/`[s]` duration tokens
/// and CJK date markers inside quotes).
fn inspect_format_code(code: &str) -> (String, bool) {
    let mut tokens = String::new();
    let mut has_cjk_ymd = false;
    let mut chars = code.chars().peekable();
    let mut in_quotes = false;
    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                in_quotes = false;
            } else if matches!(ch, '年' | '月' | '日') {
                has_cjk_ymd = true;
            }
            continue;
        }
        match ch {
            ';' => break,
            '"' => in_quotes = true,
            '\\' | '_' | '*' => {
                let _ = chars.next();
            }
            '[' => {
                let mut inner = String::new();
                for bc in chars.by_ref() {
                    if bc == ']' {
                        break;
                    }
                    inner.push(bc);
                }
                let lower = inner.trim().to_ascii_lowercase();
                if matches!(lower.as_str(), "h" | "hh" | "m" | "mm" | "s" | "ss") {
                    tokens.push('[');
                    tokens.push_str(&lower);
                    tokens.push(']');
                }
            }
            other => {
                if matches!(other, '年' | '月' | '日') {
                    has_cjk_ymd = true;
                }
                tokens.push(other.to_ascii_lowercase());
            }
        }
    }
    (tokens, has_cjk_ymd)
}

fn is_date_or_time_format(num_fmt_id: u32, format_code: &str) -> bool {
    if matches!(num_fmt_id, 14..=22 | 27..=36 | 45..=47 | 50..=58) {
        return true;
    }
    let trimmed = format_code.trim();
    if trimmed.is_empty()
        || trimmed.eq_ignore_ascii_case("general")
        || trimmed == "@"
    {
        return false;
    }
    let (tokens, _) = inspect_format_code(trimmed);
    if tokens.contains("[h]") || tokens.contains("[m]") || tokens.contains("[s]") {
        return true;
    }
    // Reject obvious numeric/scientific/fraction/currency placeholders unless
    // accompanied by clear date/time placeholders.
    let has_date_tokens = tokens.contains('y') || tokens.contains('d');
    let has_time_tokens = tokens.contains('h') || tokens.contains('s');
    if has_date_tokens || has_time_tokens {
        return true;
    }
    false
}

fn format_excel_serial(
    serial: f64,
    num_fmt_id: u32,
    format_code: &str,
    date1904: bool,
) -> Option<String> {
    if !serial.is_finite() || serial < -1.0 || serial > 2_958_465.999 {
        return None;
    }
    let mut day_int = serial.floor() as i64;
    let frac = (serial - serial.floor()).max(0.0);
    let mut total_secs = (frac * 86_400.0).round() as u32;
    if total_secs >= 86_400 {
        day_int += 1;
        total_secs = 0;
    }
    let hh = total_secs / 3600;
    let mm = (total_secs % 3600) / 60;
    let ss = total_secs % 60;

    let (year, month, day) = if date1904 {
        civil_from_days(day_int - 24_107)
    } else if day_int == 60 {
        // Historical Excel 1900-02-29 leap year bug
        (1900, 2, 29)
    } else if day_int < 60 {
        civil_from_days(day_int - 25_568)
    } else {
        civil_from_days(day_int - 25_569)
    };

    // Built-in Excel short date (14) on Chinese Windows Excel is yyyy/m/d,
    // even though OOXML spec / umya uses "mm-dd-yy" as US placeholder.
    if num_fmt_id == 14 {
        return if total_secs == 0 {
            Some(format!("{}/{}/{}", year, month, day))
        } else {
            Some(format!("{}/{}/{} {:02}:{:02}", year, month, day, hh, mm))
        };
    }
    if matches!(num_fmt_id, 18..=21 | 45..=47) {
        return if ss > 0 || matches!(num_fmt_id, 19 | 21 | 46 | 47) {
            Some(format!("{:02}:{:02}:{:02}", hh, mm, ss))
        } else {
            Some(format!("{:02}:{:02}", hh, mm))
        };
    }
    if num_fmt_id == 22 {
        return Some(format!("{}/{}/{} {:02}:{:02}", year, month, day, hh, mm));
    }

    let (tokens, has_cjk_ymd) = inspect_format_code(format_code);
    if tokens.contains("[h]") {
        let total_hours = (day_int.max(0) as u64) * 24 + hh as u64;
        return if tokens.contains('s') {
            Some(format!("{}:{:02}:{:02}", total_hours, mm, ss))
        } else {
            Some(format!("{}:{:02}", total_hours, mm))
        };
    }

    let has_y = tokens.contains('y');
    let has_d = tokens.contains('d');
    let has_h = tokens.contains('h');
    let has_s = tokens.contains('s');
    let has_date_part = has_y || has_d || matches!(num_fmt_id, 15..=17 | 27..=36 | 50..=58);
    let has_time_part = has_h || has_s;

    if !has_date_part && has_time_part {
        return if has_s || ss > 0 {
            Some(format!("{:02}:{:02}:{:02}", hh, mm, ss))
        } else {
            Some(format!("{:02}:{:02}", hh, mm))
        };
    }
    if day_int == 0 && !date1904 && total_secs > 0 {
        return Some(if ss > 0 {
            format!("{:02}:{:02}:{:02}", hh, mm, ss)
        } else {
            format!("{:02}:{:02}", hh, mm)
        });
    }

    let date_str = if has_cjk_ymd {
        if has_y && has_d {
            format!("{}年{}月{}日", year, month, day)
        } else if has_y {
            format!("{}年{}月", year, month)
        } else {
            format!("{}月{}日", month, day)
        }
    } else if tokens.contains('-') {
        let pad_m = tokens.contains("mm");
        let pad_d = tokens.contains("dd");
        let ms = if pad_m {
            format!("{:02}", month)
        } else {
            format!("{}", month)
        };
        let ds = if pad_d {
            format!("{:02}", day)
        } else {
            format!("{}", day)
        };
        if has_y && has_d {
            format!("{}-{}-{}", year, ms, ds)
        } else if has_y {
            format!("{}-{}", year, ms)
        } else {
            format!("{}-{}", ms, ds)
        }
    } else {
        let pad_m = tokens.contains("mm");
        let pad_d = tokens.contains("dd");
        let ms = if pad_m {
            format!("{:02}", month)
        } else {
            format!("{}", month)
        };
        let ds = if pad_d {
            format!("{:02}", day)
        } else {
            format!("{}", day)
        };
        if has_y || !has_d {
            format!("{}/{}/{}", year, ms, ds)
        } else {
            format!("{}/{}", ms, ds)
        }
    };

    if has_time_part || total_secs > 0 {
        let time_str = if has_s || ss > 0 {
            format!("{:02}:{:02}:{:02}", hh, mm, ss)
        } else {
            format!("{:02}:{:02}", hh, mm)
        };
        Some(format!("{} {}", date_str, time_str))
    } else {
        Some(date_str)
    }
}

fn parse_date_string_to_serial(raw: &str, date1904: bool) -> Option<f64> {
    let s = raw.trim();
    if s.is_empty() {
        return None;
    }
    let (date_part, time_part) = match s.split_once(char::is_whitespace) {
        Some((d, t)) => (d.trim(), Some(t.trim())),
        None => (s, None),
    };

    let (year, month, day): (i32, u32, u32) = if let Some(rest) = date_part.strip_suffix('日') {
        let (y_str, md) = rest.split_once('年')?;
        let (m_str, d_str) = md.split_once('月')?;
        (
            y_str.parse().ok()?,
            m_str.parse().ok()?,
            d_str.parse().ok()?,
        )
    } else {
        let sep = if date_part.contains('/') {
            '/'
        } else if date_part.contains('-') {
            '-'
        } else if date_part.contains('.') {
            '.'
        } else {
            return None;
        };
        let parts: Vec<&str> = date_part.split(sep).collect();
        if parts.len() != 3 {
            return None;
        }
        (
            parts[0].parse().ok()?,
            parts[1].parse().ok()?,
            parts[2].parse().ok()?,
        )
    };

    if !(1900..=9999).contains(&year) || !(1..=12).contains(&month) || !(1..=31).contains(&day) {
        return None;
    }
    let unix_days = days_from_civil(year, month, day);
    // Reject invalid calendar dates such as 2026/02/30.
    if civil_from_days(unix_days) != (year, month, day) {
        return None;
    }

    let frac = if let Some(tp) = time_part {
        let tparts: Vec<&str> = tp.split(':').collect();
        if tparts.len() < 2 || tparts.len() > 3 {
            return None;
        }
        let hh: u32 = tparts[0].parse().ok()?;
        let mm: u32 = tparts[1].parse().ok()?;
        let ss: u32 = if tparts.len() == 3 {
            tparts[2].parse().ok()?
        } else {
            0
        };
        if hh >= 24 || mm >= 60 || ss >= 60 {
            return None;
        }
        (hh * 3600 + mm * 60 + ss) as f64 / 86_400.0
    } else {
        0.0
    };

    let day_serial = if date1904 {
        unix_days + 24_107
    } else {
        let s1900 = unix_days + 25_569;
        if s1900 <= 60 {
            unix_days + 25_568
        } else {
            s1900
        }
    };
    Some(day_serial as f64 + frac)
}

fn read_xlsx_is_date1904(path: &Path) -> bool {
    let Ok(file) = File::open(path) else {
        return false;
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        return false;
    };
    let Ok(wb_file) = archive.by_name("xl/workbook.xml") else {
        return false;
    };
    let Ok(wb_bytes) = read_limited(wb_file, MAX_XML_BYTES, "workbook.xml") else {
        return false;
    };
    let mut xml = XmlReader::from_reader(wb_bytes.as_slice());
    let mut buf = Vec::new();
    while let Ok(ev) = xml.read_event_into(&mut buf) {
        match ev {
            XmlEvent::Empty(ref e) | XmlEvent::Start(ref e)
                if e.name().local_name().as_ref() == b"workbookPr" =>
            {
                for attr in e.attributes().flatten() {
                    if attr.key.local_name().as_ref() == b"date1904" {
                        let val = String::from_utf8_lossy(&attr.value);
                        return val == "1" || val.eq_ignore_ascii_case("true");
                    }
                }
            }
            XmlEvent::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    false
}

fn extract_border_side(b: &Border) -> Option<CellBorderSide> {
    let style = match b.get_style() {
        BorderStyleValues::None => return None,
        BorderStyleValues::Thin | BorderStyleValues::Hair => "thin",
        BorderStyleValues::Medium => "medium",
        BorderStyleValues::Thick => "thick",
        BorderStyleValues::Dotted => "dotted",
        BorderStyleValues::Double => "double",
        BorderStyleValues::Dashed
        | BorderStyleValues::MediumDashed
        | BorderStyleValues::DashDot
        | BorderStyleValues::DashDotDot
        | BorderStyleValues::MediumDashDot
        | BorderStyleValues::MediumDashDotDot
        | BorderStyleValues::SlantDashDot => "dashed",
    };
    let color = normalize_hex_color(b.get_color().get_argb())
        .or_else(|| Some("#000000".to_string()));
    Some(CellBorderSide {
        style: style.to_string(),
        color,
    })
}

fn write_border_side(target: &mut Border, side: Option<&CellBorderSide>) {
    match side {
        Some(s) => {
            let b_style = match s.style.as_str() {
                "medium" => BorderStyleValues::Medium,
                "thick" => BorderStyleValues::Thick,
                "dashed" => BorderStyleValues::Dashed,
                "dotted" => BorderStyleValues::Dotted,
                "double" => BorderStyleValues::Double,
                _ => BorderStyleValues::Thin,
            };
            target.set_style(b_style);
            let color_hex = s.color.as_deref().unwrap_or("#000000");
            target.get_color_mut().set_argb(to_argb(color_hex));
        }
        None => {
            target.set_style(BorderStyleValues::None);
        }
    }
}

fn encode_num_fmt_tag(nf_id: u32, nf_code: &str) -> String {
    if !nf_code.is_empty() && nf_id >= 164 {
        nf_code.to_string()
    } else {
        format!("id:{}", nf_id)
    }
}

/// Excel sheet-name rules: 1-31 chars, none of []:*?/\\, not blank.
pub fn validate_sheet_name(name: &str) -> Result<(), String> {
    let trimmed = name.trim();
    if trimmed.is_empty() {
        return Err("工作表名称不能为空".to_string());
    }
    if trimmed.chars().count() > 31 {
        return Err(format!("工作表名称超过 31 个字符: {}", name));
    }
    if trimmed.chars().any(|c| "[]:*?/\\".contains(c)) {
        return Err(format!("工作表名称包含非法字符 []:*?/\\ : {}", name));
    }
    if trimmed.eq_ignore_ascii_case("History") {
        return Err("工作表名称不能为 History（Excel 保留名）".to_string());
    }
    Ok(())
}

fn read_xlsx_normal_font(path: &Path) -> (Option<String>, Option<f64>) {
    let Ok(file) = File::open(path) else {
        return (None, None);
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        return (None, None);
    };
    let Ok(styles_file) = archive.by_name("xl/styles.xml") else {
        return (None, None);
    };
    let Ok(bytes) = read_limited(styles_file, MAX_XML_BYTES, "styles.xml") else {
        return (None, None);
    };
    let mut xml = XmlReader::from_reader(bytes.as_slice());
    let mut buf = Vec::new();
    let mut in_fonts = false;
    let mut in_first_font = false;
    let mut font_name: Option<String> = None;
    let mut font_size: Option<f64> = None;
    while let Ok(ev) = xml.read_event_into(&mut buf) {
        match ev {
            XmlEvent::Start(ref e) => {
                let local = e.name().local_name();
                if local.as_ref() == b"fonts" {
                    in_fonts = true;
                } else if in_fonts && local.as_ref() == b"font" {
                    in_first_font = true;
                } else if in_first_font && local.as_ref() == b"name" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val" {
                            let v = String::from_utf8_lossy(&attr.value).trim().to_string();
                            if !v.is_empty() {
                                font_name = Some(v);
                            }
                        }
                    }
                } else if in_first_font && local.as_ref() == b"sz" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val" {
                            if let Ok(sz) = String::from_utf8_lossy(&attr.value).trim().parse::<f64>() {
                                if sz.is_finite() && sz > 0.0 {
                                    font_size = Some(sz);
                                }
                            }
                        }
                    }
                }
            }
            XmlEvent::Empty(ref e) if in_first_font => {
                let local = e.name().local_name();
                if local.as_ref() == b"name" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val" {
                            let v = String::from_utf8_lossy(&attr.value).trim().to_string();
                            if !v.is_empty() {
                                font_name = Some(v);
                            }
                        }
                    }
                } else if local.as_ref() == b"sz" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val" {
                            if let Ok(sz) = String::from_utf8_lossy(&attr.value).trim().parse::<f64>() {
                                if sz.is_finite() && sz > 0.0 {
                                    font_size = Some(sz);
                                }
                            }
                        }
                    }
                }
            }
            XmlEvent::End(ref e) => {
                let local = e.name().local_name();
                if in_first_font && local.as_ref() == b"font" {
                    break;
                }
                if local.as_ref() == b"fonts" {
                    break;
                }
            }
            XmlEvent::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    (font_name, font_size)
}

fn compute_col_width_mdw(font_name: Option<&str>, font_size_pt: Option<f64>) -> f64 {
    let is_cjk = font_name
        .map(|n| {
            let lower = n.to_ascii_lowercase();
            !n.is_ascii()
                || lower.contains("simsun")
                || lower.contains("nsimsun")
                || lower.contains("dengxian")
                || lower.contains("yahei")
                || lower.contains("simhei")
                || lower.contains("kaiti")
                || lower.contains("fangsong")
                || lower.contains("songti")
                || lower.contains("heiti")
        })
        .unwrap_or(false);
    let base = if is_cjk { 8.0 } else { DEFAULT_COL_WIDTH_MDW };
    match font_size_pt {
        Some(sz) if sz.is_finite() && sz > 12.5 => (base * sz / 12.0).clamp(6.0, 12.0),
        Some(sz) if sz.is_finite() && sz > 0.0 && sz < 9.5 => (base * sz / 11.0).clamp(6.0, 12.0),
        _ => base,
    }
}

fn width_units_to_px_mdw(width_units: f64, mdw: f64) -> Option<f64> {
    if !width_units.is_finite() || width_units <= 0.0 {
        return None;
    }
    Some((width_units * mdw + 5.0).clamp(MIN_COL_WIDTH_PX, MAX_COL_WIDTH_PX))
}

fn px_to_width_units_mdw(px: f64, mdw: f64) -> f64 {
    let safe_mdw = if mdw.is_finite() && (4.0..=16.0).contains(&mdw) {
        mdw
    } else {
        DEFAULT_COL_WIDTH_MDW
    };
    let units = ((px - 5.0).max(safe_mdw) / safe_mdw).clamp(
        MIN_COL_WIDTH_PX / safe_mdw,
        MAX_COL_WIDTH_PX / safe_mdw,
    );
    (units * 100.0).round() / 100.0
}

fn resolve_sheet_xml_entry(
    archive: &mut ZipArchive<File>,
    sheet_name: &str,
    sheet_idx: usize,
) -> String {
    let fallback = format!("xl/worksheets/sheet{}.xml", sheet_idx + 1);
    let mut r_id: Option<String> = None;
    if let Ok(wb_file) = archive.by_name("xl/workbook.xml") {
        if let Ok(wb_bytes) = read_limited(wb_file, MAX_XML_BYTES, "workbook.xml") {
            let mut xml = XmlReader::from_reader(wb_bytes.as_slice());
            let mut buf = Vec::new();
            let mut pos = 0usize;
            while let Ok(ev) = xml.read_event_into(&mut buf) {
                match ev {
                    XmlEvent::Empty(ref e) | XmlEvent::Start(ref e)
                        if e.name().local_name().as_ref() == b"sheet" =>
                    {
                        let mut name_val = None;
                        let mut id_val = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.local_name().as_ref() {
                                b"name" => {
                                    name_val = attr
                                        .unescape_value()
                                        .ok()
                                        .map(|c| c.into_owned())
                                        .or_else(|| {
                                            Some(String::from_utf8_lossy(&attr.value).into_owned())
                                        });
                                }
                                b"id" => {
                                    id_val = Some(String::from_utf8_lossy(&attr.value).into_owned())
                                }
                                _ => {}
                            }
                        }
                        if name_val.as_deref() == Some(sheet_name) || pos == sheet_idx {
                            r_id = id_val;
                            if name_val.as_deref() == Some(sheet_name) {
                                break;
                            }
                        }
                        pos += 1;
                    }
                    XmlEvent::Eof => break,
                    _ => {}
                }
                buf.clear();
            }
        }
    }
    let Some(r_id) = r_id else {
        return fallback;
    };
    let Ok(rels_file) = archive.by_name("xl/_rels/workbook.xml.rels") else {
        return fallback;
    };
    let Ok(rels_bytes) = read_limited(rels_file, MAX_XML_BYTES, "workbook.xml.rels") else {
        return fallback;
    };
    let mut xml = XmlReader::from_reader(rels_bytes.as_slice());
    let mut buf = Vec::new();
    while let Ok(ev) = xml.read_event_into(&mut buf) {
        match ev {
            XmlEvent::Empty(ref e) | XmlEvent::Start(ref e)
                if e.name().local_name().as_ref() == b"Relationship" =>
            {
                let mut id_val = None;
                let mut target_val = None;
                for attr in e.attributes().flatten() {
                    match attr.key.local_name().as_ref() {
                        b"Id" => id_val = Some(String::from_utf8_lossy(&attr.value).into_owned()),
                        b"Target" => {
                            target_val = Some(String::from_utf8_lossy(&attr.value).into_owned())
                        }
                        _ => {}
                    }
                }
                if id_val.as_deref() == Some(r_id.as_str()) {
                    if let Some(t) = target_val {
                        let norm = t.replace('\\', "/");
                        let trimmed = norm.trim_start_matches('/');
                        return if trimmed.starts_with("xl/") {
                            trimmed.to_string()
                        } else {
                            format!("xl/{}", trimmed.trim_start_matches("./"))
                        };
                    }
                }
            }
            XmlEvent::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    fallback
}

/// Fallback reader for `<cols>/<col>` when umya-spreadsheet misses
/// non-self-closing `<col>...</col>` or namespace-prefixed `<x:cols>` tags.
fn read_xlsx_sheet_col_widths_fallback(
    path: &Path,
    sheet_name: &str,
    sheet_idx: usize,
) -> HashMap<u32, f64> {
    let mut result = HashMap::new();
    let Ok(file) = File::open(path) else {
        return result;
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        return result;
    };
    let entry_name = resolve_sheet_xml_entry(&mut archive, sheet_name, sheet_idx);
    let Ok(entry) = archive.by_name(&entry_name) else {
        return result;
    };
    let Ok(bytes) = read_limited(entry, MAX_XML_BYTES, &entry_name) else {
        return result;
    };

    let mut xml = XmlReader::from_reader(bytes.as_slice());
    let mut buf = Vec::new();
    let mut in_cols = false;
    while let Ok(ev) = xml.read_event_into(&mut buf) {
        match ev {
            XmlEvent::Start(ref e) if e.name().local_name().as_ref() == b"cols" => {
                in_cols = true;
            }
            XmlEvent::End(ref e) if e.name().local_name().as_ref() == b"cols" => {
                break;
            }
            XmlEvent::Empty(ref e) | XmlEvent::Start(ref e)
                if in_cols && e.name().local_name().as_ref() == b"col" =>
            {
                let mut min_col = None;
                let mut max_col = None;
                let mut width = None;
                for attr in e.attributes().flatten() {
                    let key = attr.key.local_name();
                    let val = String::from_utf8_lossy(&attr.value);
                    match key.as_ref() {
                        b"min" => min_col = val.parse::<u32>().ok(),
                        b"max" => max_col = val.parse::<u32>().ok(),
                        b"width" => width = val.parse::<f64>().ok(),
                        _ => {}
                    }
                }
                if let (Some(min_c), Some(max_c), Some(w)) = (min_col, max_col, width) {
                    if w.is_finite() && w > 0.0 && min_c >= 1 && min_c <= MAX_EDIT_COLS as u32 {
                        let upper = max_c.min(MAX_EDIT_COLS as u32);
                        for col_num in min_c..=upper {
                            result.insert(col_num, w);
                        }
                    }
                }
            }
            XmlEvent::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    result
}

#[derive(Default)]
struct SheetXmlPrintMeta {
    fit_to_page: bool,
    grid_lines: Option<bool>,
    headings: Option<bool>,
}

fn parse_xml_bool_attr(val: &str) -> bool {
    let t = val.trim();
    t == "1" || t.eq_ignore_ascii_case("true")
}

fn read_xlsx_sheet_xml_print_meta(
    path: &Path,
    sheet_name: &str,
    sheet_idx: usize,
) -> SheetXmlPrintMeta {
    let mut meta = SheetXmlPrintMeta::default();
    let Ok(file) = File::open(path) else {
        return meta;
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        return meta;
    };
    let entry_name = resolve_sheet_xml_entry(&mut archive, sheet_name, sheet_idx);
    let Ok(entry) = archive.by_name(&entry_name) else {
        return meta;
    };
    let Ok(bytes) = read_limited(entry, MAX_XML_BYTES, &entry_name) else {
        return meta;
    };

    let mut xml = XmlReader::from_reader(bytes.as_slice());
    let mut buf = Vec::new();
    let mut in_sheet_data = false;
    while let Ok(ev) = xml.read_event_into(&mut buf) {
        match ev {
            XmlEvent::Start(ref e) => {
                let local = e.name().local_name();
                if local.as_ref() == b"sheetData" {
                    in_sheet_data = true;
                } else if !in_sheet_data && local.as_ref() == b"pageSetUpPr" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"fitToPage" {
                            meta.fit_to_page =
                                parse_xml_bool_attr(&String::from_utf8_lossy(&attr.value));
                        }
                    }
                } else if !in_sheet_data && local.as_ref() == b"printOptions" {
                    for attr in e.attributes().flatten() {
                        let k = attr.key.local_name();
                        let v = String::from_utf8_lossy(&attr.value);
                        if k.as_ref() == b"gridLines" {
                            meta.grid_lines = Some(parse_xml_bool_attr(&v));
                        } else if k.as_ref() == b"headings" {
                            meta.headings = Some(parse_xml_bool_attr(&v));
                        }
                    }
                }
            }
            XmlEvent::Empty(ref e) if !in_sheet_data => {
                let local = e.name().local_name();
                if local.as_ref() == b"pageSetUpPr" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"fitToPage" {
                            meta.fit_to_page =
                                parse_xml_bool_attr(&String::from_utf8_lossy(&attr.value));
                        }
                    }
                } else if local.as_ref() == b"printOptions" {
                    for attr in e.attributes().flatten() {
                        let k = attr.key.local_name();
                        let v = String::from_utf8_lossy(&attr.value);
                        if k.as_ref() == b"gridLines" {
                            meta.grid_lines = Some(parse_xml_bool_attr(&v));
                        } else if k.as_ref() == b"headings" {
                            meta.headings = Some(parse_xml_bool_attr(&v));
                        }
                    }
                }
            }
            XmlEvent::End(ref e) if e.name().local_name().as_ref() == b"sheetData" => {
                in_sheet_data = false;
            }
            XmlEvent::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    meta
}

fn parse_print_title_rows(raw_addr: &str, sheet_name: &str) -> Option<(usize, usize)> {
    for part in split_top_level_commas(raw_addr) {
        let trimmed = part.trim();
        let range_part = if let Some(bang_idx) = trimmed.rfind('!') {
            let prefix = unquote_sheet_prefix(&trimmed[..bang_idx]);
            if !prefix.eq_ignore_ascii_case(sheet_name.trim()) {
                continue;
            }
            trimmed[bang_idx + 1..].trim()
        } else {
            trimmed
        };
        let mut halves = range_part.split(':');
        let a_raw = halves.next()?.trim().replace('$', "");
        let b_raw = halves.next()?.trim().replace('$', "");
        if halves.next().is_some() {
            continue;
        }
        if !a_raw.is_empty()
            && !b_raw.is_empty()
            && a_raw.chars().all(|c| c.is_ascii_digit())
            && b_raw.chars().all(|c| c.is_ascii_digit())
        {
            if let (Ok(r0), Ok(r1)) = (a_raw.parse::<usize>(), b_raw.parse::<usize>()) {
                if r0 >= 1 && r1 >= 1 && r0 <= MAX_EDIT_ROWS && r1 <= MAX_EDIT_ROWS {
                    let lo = (r0 - 1).min(r1 - 1);
                    let hi = (r0 - 1).max(r1 - 1);
                    return Some((lo, hi));
                }
            }
        }
    }
    None
}

fn inch_to_mm(inches: f64) -> Option<f64> {
    if !inches.is_finite() || inches <= 0.0 {
        return None;
    }
    Some(((inches * 25.4 * 10.0).round() / 10.0).clamp(0.0, 60.0))
}

fn extract_xlsx_page_setup(
    ws: &umya_spreadsheet::Worksheet,
    meta: SheetXmlPrintMeta,
    print_title_rows: Option<(usize, usize)>,
) -> Option<SheetPageSetup> {
    let ps = ws.get_page_setup();
    let paper_size = match *ps.get_paper_size() {
        9 => Some("A4".to_string()),
        11 => Some("A5".to_string()),
        8 => Some("A3".to_string()),
        1 => Some("Letter".to_string()),
        _ => None,
    };
    let orientation = match ps.get_orientation() {
        OrientationValues::Landscape => Some("landscape".to_string()),
        OrientationValues::Portrait => Some("portrait".to_string()),
        OrientationValues::Default => None,
    };
    let raw_scale = *ps.get_scale();
    let scale = if (10..=400).contains(&raw_scale) {
        Some(raw_scale)
    } else {
        None
    };
    let (fit_to_width, fit_to_height) = if meta.fit_to_page {
        (Some(*ps.get_fit_to_width()), Some(*ps.get_fit_to_height()))
    } else {
        (None, None)
    };
    let pm = ws.get_page_margins();
    let margin_left_mm = inch_to_mm(*pm.get_left());
    let margin_right_mm = inch_to_mm(*pm.get_right());
    let margin_top_mm = inch_to_mm(*pm.get_top());
    let margin_bottom_mm = inch_to_mm(*pm.get_bottom());

    let po = ws.get_print_options();
    let horizontal_centered = *po.get_horizontal_centered();
    let vertical_centered = *po.get_vertical_centered();

    if paper_size.is_none()
        && orientation.is_none()
        && scale.is_none()
        && !meta.fit_to_page
        && margin_left_mm.is_none()
        && margin_right_mm.is_none()
        && margin_top_mm.is_none()
        && margin_bottom_mm.is_none()
        && !horizontal_centered
        && !vertical_centered
        && meta.grid_lines.is_none()
        && meta.headings.is_none()
        && print_title_rows.is_none()
    {
        return None;
    }

    Some(SheetPageSetup {
        paper_size,
        orientation,
        scale,
        fit_to_page: meta.fit_to_page,
        fit_to_width,
        fit_to_height,
        margin_left_mm,
        margin_right_mm,
        margin_top_mm,
        margin_bottom_mm,
        horizontal_centered,
        vertical_centered,
        grid_lines: meta.grid_lines,
        headings: meta.headings,
        print_title_rows,
    })
}

/// Deduplicate `Column` entries per `col_num` inside `1..=max_col` so
/// overlapping `<col>` ranges from Excel/WPS never leave a stale duplicate
/// width after the updated entry when serialized.
fn dedup_column_dimensions(ws: &mut umya_spreadsheet::Worksheet, max_col: u32) {
    let default_style = Style::default();
    let dims = ws.get_column_dimensions_mut();
    let mut keep_idx_by_col: HashMap<u32, (usize, bool)> = HashMap::new();
    for (idx, cd) in dims.iter().enumerate() {
        let col_num = *cd.get_col_num();
        if col_num == 0 || col_num > max_col {
            continue;
        }
        let has_style = cd.get_style() != &default_style;
        match keep_idx_by_col.get(&col_num) {
            // Prefer keeping an entry with a custom style; otherwise keep the
            // later entry (OOXML last-wins semantics).
            Some(&(_, prev_has_style)) if prev_has_style && !has_style => {}
            _ => {
                keep_idx_by_col.insert(col_num, (idx, has_style));
            }
        }
    }
    let mut cursor = 0usize;
    dims.retain(|cd| {
        let idx = cursor;
        cursor += 1;
        let col_num = *cd.get_col_num();
        if col_num == 0 || col_num > max_col {
            return true;
        }
        keep_idx_by_col
            .get(&col_num)
            .map(|&(keep_idx, _)| keep_idx == idx)
            .unwrap_or(true)
    });
}

fn open_xlsx(path: &Path, is_xlsm: bool) -> Result<SpreadsheetData, String> {
    let entries = validate_zip_package(path)?;
    let mut warnings: Vec<String> = Vec::new();
    if is_xlsm || entries.iter().any(|e| e.name.eq_ignore_ascii_case("xl/vbaProject.bin")) {
        warnings.push(
            "该工作簿包含宏（VBA）。LiteOffice 不会执行宏；另存为 .xlsx 时宏会被移除。"
                .to_string(),
        );
    }
    if entries
        .iter()
        .any(|e| e.name.to_ascii_lowercase().contains("externallink"))
    {
        warnings.push("该工作簿包含外部链接，LiteOffice 不会更新外部数据。".to_string());
    }

    let book: Spreadsheet =
        reader::xlsx::read(path).map_err(|e| format!("读取 .xlsx 文件失败: {}", e))?;
    let date1904 = read_xlsx_is_date1904(path);
    let (default_font_family, default_font_size) = read_xlsx_normal_font(path);
    let col_width_mdw = compute_col_width_mdw(default_font_family.as_deref(), default_font_size);

    let mut sheets = Vec::new();
    let mut truncated_any = false;
    let mut load_incomplete = false;
    let mut total_cells = 0usize;
    let sheet_total = book.get_sheet_collection().len();
    if sheet_total > MAX_SHEETS {
        load_incomplete = true;
        warnings.push(format!(
            "工作簿共有 {} 个工作表，仅加载前 {} 个；保存时请另存为新文件以免丢失其余工作表。",
            sheet_total, MAX_SHEETS
        ));
        truncated_any = true;
    }

    for (sheet_idx, ws) in book.get_sheet_collection().iter().take(MAX_SHEETS).enumerate() {
        let name = ws.get_name().to_string();
        let (max_col_raw, max_row_raw) = ws.get_highest_column_and_row();
        let total_rows = max_row_raw as usize;
        let total_cols = max_col_raw as usize;
        let max_row = total_rows.min(MAX_EDIT_ROWS);
        let default_width_px = width_units_to_px_mdw(
            *ws.get_sheet_format_properties().get_default_column_width(),
            col_width_mdw,
        )
        .unwrap_or(DEFAULT_XLSX_COL_WIDTH_PX);

        // Build effective column width map (last-wins on overlapping <col> ranges).
        let mut width_map: HashMap<u32, f64> = HashMap::new();
        for cd in ws.get_column_dimensions() {
            let col_num = *cd.get_col_num();
            if col_num >= 1 && col_num <= MAX_EDIT_COLS as u32 {
                width_map.insert(col_num, *cd.get_width());
            }
        }
        if width_map.is_empty() {
            width_map = read_xlsx_sheet_col_widths_fallback(path, &name, sheet_idx);
        }

        // Keep blank trailing columns whose custom width differs from default.
        let mut max_custom_col = 0usize;
        if width_map.len() < MAX_EDIT_COLS {
            for (&col_num, &w_units) in &width_map {
                if let Some(px) = width_units_to_px_mdw(w_units, col_width_mdw) {
                    if (px - default_width_px).abs() > 1.0 {
                        max_custom_col = max_custom_col.max(col_num as usize);
                    }
                }
            }
        } else {
            // Check whether entries vary from one another rather than one sheet-wide default.
            let mut first = None;
            let mut all_same = true;
            for &w_units in width_map.values() {
                match first {
                    None => first = Some(w_units),
                    Some(f) if (f - w_units).abs() > 0.01 => {
                        all_same = false;
                        break;
                    }
                    _ => {}
                }
            }
            if !all_same {
                for (&col_num, &w_units) in &width_map {
                    if let Some(px) = width_units_to_px_mdw(w_units, col_width_mdw) {
                        if (px - default_width_px).abs() > 1.0 {
                            max_custom_col = max_custom_col.max(col_num as usize);
                        }
                    }
                }
            }
        }

        let max_col = total_cols.max(max_custom_col).min(MAX_EDIT_COLS);
        let truncated = total_rows > MAX_EDIT_ROWS;
        let truncated_cols = total_cols > MAX_EDIT_COLS;
        if truncated || truncated_cols {
            truncated_any = true;
        }

        let raw_print_area = ws
            .get_defined_names()
            .iter()
            .find(|dn| dn.get_name().eq_ignore_ascii_case("_xlnm.Print_Area"))
            .or_else(|| {
                book.get_defined_names().iter().find(|dn| {
                    dn.get_name().eq_ignore_ascii_case("_xlnm.Print_Area")
                        && ((dn.has_local_sheet_id()
                            && *dn.get_local_sheet_id() as usize == sheet_idx)
                            || parse_print_area_address(&dn.get_address(), &name, 1, 1).is_some())
                })
            })
            .map(|dn| dn.get_address());

        let (print_area, multi_print_area) = match raw_print_area {
            Some(addr) => match parse_print_area_address(
                &addr,
                &name,
                max_row.max(30),
                max_col.max(12),
            ) {
                Some((pa, multi)) => (Some(pa), multi),
                None => (None, false),
            },
            None => (None, false),
        };
        if multi_print_area {
            warnings.push(format!(
                "工作表「{}」包含多段不连续打印区域，已自动合并为其外接矩形显示与预览。",
                name
            ));
        }

        let display_rows = max_row
            .max(print_area.as_ref().map(|p| p.end_row + 1).unwrap_or(0))
            .max(30);
        let display_cols = max_col
            .max(print_area.as_ref().map(|p| p.end_col + 1).unwrap_or(0))
            .max(12);

        let mut col_widths = Vec::with_capacity(display_cols);
        for c in 1..=display_cols {
            let width_px = width_map
                .get(&(c as u32))
                .and_then(|&w| width_units_to_px_mdw(w, col_width_mdw))
                .unwrap_or(default_width_px);
            col_widths.push(width_px.round());
        }

        // Read custom row heights (pt -> px)
        let default_row_ht = *ws.get_sheet_format_properties().get_default_row_height();
        let mut row_heights_map: HashMap<usize, f64> = HashMap::new();
        let mut max_custom_row_idx = 0usize;
        for row_dim in ws.get_row_dimensions() {
            let row_num = *row_dim.get_row_num() as usize;
            let ht_pt = *row_dim.get_height();
            if row_num >= 1 && row_num <= display_rows && ht_pt > 0.0 {
                let is_custom = *row_dim.get_custom_height()
                    || default_row_ht <= 0.0
                    || (ht_pt - default_row_ht).abs() > 0.5;
                if is_custom {
                    let px = (ht_pt * ROW_HEIGHT_PX_PER_PT).clamp(18.0, 800.0).round();
                    let idx = row_num - 1;
                    row_heights_map.insert(idx, px);
                    max_custom_row_idx = max_custom_row_idx.max(idx + 1);
                }
            }
        }
        let mut row_heights = Vec::new();
        if max_custom_row_idx > 0 {
            row_heights.resize(max_custom_row_idx, 0.0);
            for (idx, px) in row_heights_map {
                row_heights[idx] = px;
            }
        }

        let mut cells = Vec::new();
        let mut sheet_truncated = truncated;
        // Once the cell cap is hit, this and every later sheet are missing
        // cells *inside* the loaded view; mark them so a preserve save does
        // not clear the omitted originals as if the user deleted them.
        let mut cells_incomplete = total_cells >= MAX_CELLS_TOTAL;
        if cells_incomplete {
            truncated_any = true;
            sheet_truncated = true;
        }
        for cell in ws.get_cell_collection() {
            if total_cells >= MAX_CELLS_TOTAL {
                truncated_any = true;
                sheet_truncated = true;
                cells_incomplete = true;
                break;
            }
            let coord = cell.get_coordinate();
            let col_num = *coord.get_col_num() as usize;
            let row_num = *coord.get_row_num() as usize;
            if row_num == 0 || col_num == 0 || row_num > MAX_EDIT_ROWS || col_num > MAX_EDIT_COLS {
                continue;
            }
            let row = row_num - 1;
            let col = col_num - 1;

            let raw_value = cell.get_value().to_string();
            let formula = if cell.is_formula() {
                let ft = cell.get_formula().trim().to_string();
                if ft.is_empty() {
                    None
                } else if ft.starts_with('=') {
                    Some(ft)
                } else {
                    Some(format!("={}", ft))
                }
            } else {
                None
            };

            let mut display_val = if formula.is_some() && raw_value.is_empty() {
                cell.get_cell_value().get_value().to_string()
            } else {
                raw_value
            };

            let st = cell.get_style();
            let mut num_fmt: Option<String> = None;
            if let Some(nf) = st.get_number_format() {
                let nf_id = *nf.get_number_format_id();
                let nf_code = nf.get_format_code();
                if is_date_or_time_format(nf_id, nf_code) {
                    num_fmt = Some(encode_num_fmt_tag(nf_id, nf_code));
                    if let Ok(serial) = display_val.trim().parse::<f64>() {
                        if let Some(formatted) =
                            format_excel_serial(serial, nf_id, nf_code, date1904)
                        {
                            display_val = formatted;
                        }
                    }
                }
            }

            let display_val: String = display_val.chars().take(MAX_CELL_TEXT_CHARS).collect();

            let mut style = CellStyle::default();
            if let Some(font) = st.get_font() {
                if *font.get_bold() {
                    style.bold = true;
                }
                if *font.get_italic() {
                    style.italic = true;
                }
                let fname = font.get_name().trim();
                if !fname.is_empty()
                    && !default_font_family
                        .as_deref()
                        .is_some_and(|d| d.eq_ignore_ascii_case(fname))
                {
                    style.font_family = Some(fname.to_string());
                }
                let fsz = *font.get_size();
                let base_sz = default_font_size.unwrap_or(11.0);
                if fsz.is_finite() && fsz > 0.0 && (fsz - base_sz).abs() > 0.25 {
                    style.font_size = Some(fsz.clamp(4.0, 96.0));
                }
                if let Some(hex) = normalize_hex_color(font.get_color().get_argb()) {
                    if hex != "#000000" {
                        style.color = Some(hex);
                    }
                }
            }
            if let Some(align) = st.get_alignment() {
                match align.get_horizontal() {
                    HorizontalAlignmentValues::Center
                    | HorizontalAlignmentValues::CenterContinuous => {
                        style.align = Some("center".to_string());
                    }
                    HorizontalAlignmentValues::Right => {
                        style.align = Some("right".to_string());
                    }
                    HorizontalAlignmentValues::Left => {
                        style.align = Some("left".to_string());
                    }
                    _ => {}
                }
                match align.get_vertical() {
                    VerticalAlignmentValues::Top => {
                        style.v_align = Some("top".to_string());
                    }
                    VerticalAlignmentValues::Center => {
                        style.v_align = Some("middle".to_string());
                    }
                    VerticalAlignmentValues::Bottom => {
                        style.v_align = Some("bottom".to_string());
                    }
                    _ => {}
                }
                if *align.get_wrap_text() {
                    style.wrap_text = true;
                }
            }
            if let Some(bg) = st.get_background_color() {
                if let Some(hex) = normalize_hex_color(bg.get_argb()) {
                    if hex != "#FFFFFF" && hex != "#000000" {
                        style.bg_color = Some(hex);
                    }
                }
            }
            if let Some(borders) = st.get_borders() {
                let parsed = CellBorders {
                    top: extract_border_side(borders.get_top_border()),
                    right: extract_border_side(borders.get_right_border()),
                    bottom: extract_border_side(borders.get_bottom_border()),
                    left: extract_border_side(borders.get_left_border()),
                };
                if !parsed.is_empty() {
                    style.borders = Some(parsed);
                }
            }

            let style_opt = if style.is_default() { None } else { Some(style) };

            if !display_val.is_empty()
                || formula.is_some()
                || style_opt.is_some()
                || num_fmt.is_some()
            {
                total_cells += 1;
                cells.push(CellEntry {
                    row,
                    col,
                    value: display_val,
                    formula,
                    style: style_opt,
                    num_fmt,
                });
            }
        }

        // Drop single-cell and overlapping merges (crafted files can carry
        // thousands of huge overlapping ranges; the frontend expands each
        // merge into a hidden-cell set, so overlaps are a freeze risk).
        let mut merges: Vec<MergeRange> = Vec::new();
        let mut merges_incomplete = ws.get_merge_cells().len() > MAX_MERGES_PER_SHEET;
        for m in ws.get_merge_cells().iter().take(MAX_MERGES_PER_SHEET) {
            let Some(range) = parse_merge_range(&m.get_range()) else {
                merges_incomplete = true;
                continue;
            };
            if range.end_row >= MAX_EDIT_ROWS || range.end_col >= MAX_EDIT_COLS {
                // Beyond the loaded view: not shown, but a preserve save
                // retains it (see save_as_xlsx), so it is not "incomplete".
                continue;
            }
            if range.start_row == range.end_row && range.start_col == range.end_col {
                merges_incomplete = true;
                continue;
            }
            if merges.iter().any(|o: &MergeRange| {
                range.start_row <= o.end_row
                    && o.start_row <= range.end_row
                    && range.start_col <= o.end_col
                    && o.start_col <= range.end_col
            }) {
                merges_incomplete = true;
                continue;
            }
            merges.push(range);
        }
        if merges_incomplete {
            warnings.push(format!(
                "工作表「{}」的合并区域过多或存在重叠，视图中已省略一部分；原位保存时将保留原合并区域不变。",
                name
            ));
        }

        // Synthesize outer borders onto each merge root cell so merged cells
        // (whose right/bottom border XML lives on the trailing sub-cells) render
        // complete box borders without losing edges.
        if !merges.is_empty() {
            let mut idx_by_coord: HashMap<(usize, usize), usize> =
                HashMap::with_capacity(cells.len());
            for (i, ce) in cells.iter().enumerate() {
                idx_by_coord.insert((ce.row, ce.col), i);
            }
            for m in &merges {
                let side_of = |r: usize, c: usize| -> Option<&CellBorders> {
                    idx_by_coord
                        .get(&(r, c))
                        .and_then(|&i| cells[i].style.as_ref())
                        .and_then(|s| s.borders.as_ref())
                };
                let top = side_of(m.start_row, m.start_col)
                    .and_then(|b| b.top.clone())
                    .or_else(|| {
                        (m.start_col..=m.end_col)
                            .find_map(|c| side_of(m.start_row, c).and_then(|b| b.top.clone()))
                    });
                let bottom = side_of(m.end_row, m.start_col)
                    .and_then(|b| b.bottom.clone())
                    .or_else(|| {
                        (m.start_col..=m.end_col)
                            .find_map(|c| side_of(m.end_row, c).and_then(|b| b.bottom.clone()))
                    });
                let left = side_of(m.start_row, m.start_col)
                    .and_then(|b| b.left.clone())
                    .or_else(|| {
                        (m.start_row..=m.end_row)
                            .find_map(|r| side_of(r, m.start_col).and_then(|b| b.left.clone()))
                    });
                let right = side_of(m.start_row, m.end_col)
                    .and_then(|b| b.right.clone())
                    .or_else(|| {
                        (m.start_row..=m.end_row)
                            .find_map(|r| side_of(r, m.end_col).and_then(|b| b.right.clone()))
                    });
                let combined = CellBorders {
                    top,
                    right,
                    bottom,
                    left,
                };
                if !combined.is_empty() {
                    if let Some(&root_idx) = idx_by_coord.get(&(m.start_row, m.start_col)) {
                        let st = cells[root_idx].style.get_or_insert_with(CellStyle::default);
                        st.borders = Some(combined);
                    } else if total_cells < MAX_CELLS_TOTAL {
                        total_cells += 1;
                        let new_idx = cells.len();
                        idx_by_coord.insert((m.start_row, m.start_col), new_idx);
                        cells.push(CellEntry {
                            row: m.start_row,
                            col: m.start_col,
                            value: String::new(),
                            formula: None,
                            style: Some(CellStyle {
                                borders: Some(combined),
                                ..Default::default()
                            }),
                            num_fmt: None,
                        });
                    }
                }
            }
        }

        let print_meta = read_xlsx_sheet_xml_print_meta(path, &name, sheet_idx);
        let raw_print_titles = ws
            .get_defined_names()
            .iter()
            .find(|dn| dn.get_name().eq_ignore_ascii_case("_xlnm.Print_Titles"))
            .or_else(|| {
                book.get_defined_names().iter().find(|dn| {
                    dn.get_name().eq_ignore_ascii_case("_xlnm.Print_Titles")
                        && ((dn.has_local_sheet_id()
                            && *dn.get_local_sheet_id() as usize == sheet_idx)
                            || parse_print_title_rows(&dn.get_address(), &name).is_some())
                })
            })
            .map(|dn| dn.get_address());
        let print_title_rows = raw_print_titles
            .as_deref()
            .and_then(|addr| parse_print_title_rows(addr, &name));
        let page_setup = extract_xlsx_page_setup(ws, print_meta, print_title_rows);

        sheets.push(SheetData {
            name,
            rows: display_rows,
            cols: display_cols,
            col_widths,
            row_heights,
            cells,
            merges,
            print_area,
            page_setup,
            total_rows,
            truncated: sheet_truncated,
            total_cols,
            truncated_cols,
            cells_incomplete,
            merges_incomplete,
        });
    }

    if sheets.is_empty() {
        sheets.push(blank_sheet("Sheet1"));
    }

    let notice = if truncated_any {
        Some(format!(
            "表格较大，当前视图仅加载前 {} 行 × {} 列。直接保存会保留视图外原有内容（原位保存时），另存为/导出 CSV 前请确认。",
            MAX_EDIT_ROWS, MAX_EDIT_COLS
        ))
    } else {
        None
    };

    Ok(SpreadsheetData {
        path: Some(path.to_string_lossy().into_owned()),
        file_name: extract_file_name(path),
        format: "xlsx".to_string(),
        encoding: None,
        sheets,
        // .xlsm must be saved as .xlsx (macros are dropped), so route it
        // through save-as instead of failing on the .xlsm target extension.
        read_only_original: is_xlsm,
        notice,
        file_modified_ms: file_modified_ms(path),
        warnings,
        load_incomplete,
        default_font_family,
        default_font_size,
        col_width_mdw: Some(col_width_mdw),
    })
}

fn calamine_cell_to_string(data: &Data) -> String {
    match data {
        Data::Empty => String::new(),
        Data::String(s) => s.clone(),
        Data::Float(f) => {
            if f.fract() == 0.0 && f.abs() < 1e15 {
                format!("{:.0}", f)
            } else {
                f.to_string()
            }
        }
        Data::Int(i) => i.to_string(),
        Data::Bool(b) => {
            if *b {
                "TRUE".to_string()
            } else {
                "FALSE".to_string()
            }
        }
        Data::DateTime(dt) => {
            let f = dt.as_f64();
            if f >= 0.0 && f < 1.0 {
                format_excel_serial(f, 21, "hh:mm:ss", false).unwrap_or_else(|| dt.to_string())
            } else {
                format_excel_serial(f, 14, "", false).unwrap_or_else(|| dt.to_string())
            }
        }
        Data::DateTimeIso(s) => s.clone(),
        Data::DurationIso(s) => s.clone(),
        Data::Error(e) => format!("#{:?}", e),
    }
}

fn open_xls(path: &Path) -> Result<SpreadsheetData, String> {
    let mut wb = open_workbook_auto(path).map_err(|e| format!("读取 .xls 文件失败: {}", e))?;
    let sheet_names = wb.sheet_names();
    let mut sheets = Vec::new();
    let mut truncated_any = false;
    let mut warnings: Vec<String> = Vec::new();
    let mut skipped: Vec<String> = Vec::new();
    let mut total_cells = 0usize;
    let mut load_incomplete = false;

    if sheet_names.len() > MAX_SHEETS {
        load_incomplete = true;
        warnings.push(format!(
            "工作簿共有 {} 个工作表，仅加载前 {} 个。",
            sheet_names.len(),
            MAX_SHEETS
        ));
        truncated_any = true;
    }

    for name in sheet_names.into_iter().take(MAX_SHEETS) {
        let range = match wb.worksheet_range(&name) {
            Ok(r) => r,
            Err(e) => {
                skipped.push(format!("「{}」({})", name, e));
                continue;
            }
        };
        let (total_rows, total_cols) = range.get_size();
        let max_row = total_rows.min(MAX_EDIT_ROWS);
        let max_col = total_cols.min(MAX_EDIT_COLS);
        let truncated = total_rows > MAX_EDIT_ROWS;
        let truncated_cols = total_cols > MAX_EDIT_COLS;
        if truncated || truncated_cols {
            truncated_any = true;
        }

        let mut cells = Vec::new();
        let mut cells_incomplete = total_cells >= MAX_CELLS_TOTAL;
        if cells_incomplete {
            truncated_any = true;
            load_incomplete = true;
        }
        'rows: for (r, row) in range.rows().enumerate().take(max_row) {
            for (c, cell) in row.iter().enumerate().take(max_col) {
                if total_cells >= MAX_CELLS_TOTAL {
                    truncated_any = true;
                    cells_incomplete = true;
                    load_incomplete = true;
                    break 'rows;
                }
                let v = calamine_cell_to_string(cell);
                if !v.is_empty() {
                    total_cells += 1;
                    cells.push(CellEntry {
                        row: r,
                        col: c,
                        value: v.chars().take(MAX_CELL_TEXT_CHARS).collect(),
                        formula: None,
                        style: None,
                        num_fmt: None,
                    });
                }
            }
        }

        let display_rows = max_row.max(30);
        let display_cols = max_col.max(12);
        sheets.push(SheetData {
            name,
            rows: display_rows,
            cols: display_cols,
            col_widths: vec![108.0; display_cols],
            row_heights: Vec::new(),
            cells,
            merges: Vec::new(),
            print_area: None,
            page_setup: None,
            total_rows,
            truncated: truncated || cells_incomplete,
            total_cols,
            truncated_cols,
            cells_incomplete,
            merges_incomplete: false,
        });
    }

    if !skipped.is_empty() {
        load_incomplete = true;
        warnings.push(format!(
            "有 {} 个工作表读取失败已被跳过：{}。保存为 .xlsx 时这些表不会包含在新文件中。",
            skipped.len(),
            skipped.join("、")
        ));
    }
    if sheets.is_empty() {
        if skipped.is_empty() {
            sheets.push(blank_sheet("Sheet1"));
        } else {
            return Err(format!("所有工作表都读取失败：{}", skipped.join("、")));
        }
    }

    let notice = if truncated_any {
        format!(
            "已读取 .xls（仅显示前 {} 行 × {} 列）；保存时将转为 .xlsx，不改动原文件。",
            MAX_EDIT_ROWS, MAX_EDIT_COLS
        )
    } else {
        "已读取旧版 .xls；编辑保存时将另存为 .xlsx，不改动原文件。".to_string()
    };

    Ok(SpreadsheetData {
        path: Some(path.to_string_lossy().into_owned()),
        file_name: extract_file_name(path),
        format: "xls".to_string(),
        encoding: None,
        sheets,
        read_only_original: true,
        notice: Some(notice),
        file_modified_ms: file_modified_ms(path),
        warnings,
        load_incomplete,
        default_font_family: None,
        default_font_size: None,
        col_width_mdw: None,
    })
}

struct CsvParsed {
    cells: Vec<CellEntry>,
    total_rows: usize,
    total_cols: usize,
    truncated: bool,
    truncated_cols: bool,
}

fn parse_csv_records_delim<R: Read>(reader: R, delimiter: u8) -> Result<CsvParsed, String> {
    let mut rdr = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_reader(reader);
    let mut cells = Vec::new();
    let mut total_rows = 0usize;
    let mut total_cols = 0usize;
    let mut truncated = false;
    let mut truncated_cols = false;

    for record_res in rdr.records() {
        if total_rows >= MAX_CSV_SCAN_ROWS {
            truncated = true;
            break;
        }
        let record =
            record_res.map_err(|e| format!("解析 CSV 第 {} 行失败: {}", total_rows + 1, e))?;
        let r = total_rows;
        total_rows += 1;
        total_cols = total_cols.max(record.len());
        if record.len() > MAX_EDIT_COLS {
            truncated_cols = true;
        }
        if r >= MAX_EDIT_ROWS {
            truncated = true;
            continue;
        }
        for (c, field) in record.iter().enumerate().take(MAX_EDIT_COLS) {
            if !field.is_empty() {
                if cells.len() >= MAX_CELLS_TOTAL {
                    truncated = true;
                    break;
                }
                cells.push(CellEntry {
                    row: r,
                    col: c,
                    value: field.chars().take(MAX_CELL_TEXT_CHARS).collect(),
                    formula: None,
                    style: None,
                    num_fmt: None,
                });
            }
        }
    }
    if total_rows > MAX_EDIT_ROWS {
        truncated = true;
    }
    Ok(CsvParsed {
        cells,
        total_rows,
        total_cols,
        truncated,
        truncated_cols,
    })
}

fn decode_utf16(bytes: &[u8], big_endian: bool) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| {
            if big_endian {
                u16::from_be_bytes([pair[0], pair[1]])
            } else {
                u16::from_le_bytes([pair[0], pair[1]])
            }
        })
        .collect();
    String::from_utf16_lossy(&units)
}

/// Sniff a non-comma delimiter (tab / semicolon exports are common) from
/// the first line. Only when commas are absent, to avoid misreading a
/// normal one-column CSV whose text happens to contain semicolons.
fn sniff_csv_delimiter(head: &[u8]) -> u8 {
    let text = String::from_utf8_lossy(head);
    let first = text.lines().find(|l| !l.trim().is_empty()).unwrap_or("");
    let commas = first.matches(',').count();
    let tabs = first.matches('\t').count();
    let semis = first.matches(';').count();
    if commas == 0 && tabs >= 1 && tabs >= semis {
        b'\t'
    } else if commas == 0 && semis >= 2 {
        b';'
    } else {
        b','
    }
}

fn open_csv(path: &Path) -> Result<SpreadsheetData, String> {
    check_existing_file(path, MAX_CSV_BYTES)?;
    let mut warnings: Vec<String> = Vec::new();

    // Sniff BOM / encoding / delimiter from the first chunk.
    let mut file = File::open(path).map_err(|e| format!("读取 CSV 文件失败: {}", e))?;
    let mut head = vec![0u8; 64 * 1024];
    let head_len = file.read(&mut head).map_err(|e| format!("读取 CSV 失败: {}", e))?;
    head.truncate(head_len);
    let delimiter = sniff_csv_delimiter(&head);
    if delimiter != b',' {
        warnings.push(format!(
            "该 CSV 使用{}分隔，已自动识别；保存时将写为逗号分隔。",
            if delimiter == b'\t' { "制表符" } else { "分号" }
        ));
    }

    let decode_gbk = |warnings: &mut Vec<String>| -> Result<CsvParsed, String> {
        let mut f = File::open(path).map_err(|e| format!("读取 CSV 文件失败: {}", e))?;
        let bytes = crate::commands::common::read_limited(&mut f, MAX_CSV_BYTES, "CSV 文件")?;
        let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(&bytes);
        let (decoded, _, had_errors) = GB18030.decode(bytes);
        if had_errors {
            warnings.push(
                "该 CSV 按 GBK 解码时有部分字节无法识别，已用 � 代替；保存前请核对内容。"
                    .to_string(),
            );
        }
        parse_csv_records_delim(decoded.as_bytes(), delimiter)
    };

    let (parsed, encoding) = if head.starts_with(&[0xFF, 0xFE]) || head.starts_with(&[0xFE, 0xFF]) {
        let big_endian = head.starts_with(&[0xFE, 0xFF]);
        file.seek(SeekFrom::Start(0)).map_err(|e| e.to_string())?;
        let bytes = crate::commands::common::read_limited(file, MAX_CSV_BYTES, "CSV 文件")?;
        let text = decode_utf16(&bytes[2.min(bytes.len())..], big_endian);
        if text.contains('\u{FFFD}') {
            warnings.push("该 CSV 为 UTF-16 编码且包含无法解码的字符，已用 � 代替。".to_string());
        }
        (
            parse_csv_records_delim(text.as_bytes(), delimiter)?,
            if big_endian { "UTF-16BE" } else { "UTF-16LE" }.to_string(),
        )
    } else if head.starts_with(&[0xEF, 0xBB, 0xBF]) {
        file.seek(SeekFrom::Start(3)).map_err(|e| e.to_string())?;
        match parse_csv_records_delim(BufReader::new(file), delimiter) {
            Ok(parsed) => (parsed, "UTF-8".to_string()),
            // BOM says UTF-8 but the body is not: fall back to GBK instead
            // of failing the whole open.
            Err(_) => (decode_gbk(&mut warnings)?, "GBK".to_string()),
        }
    } else {
        // UTF-8 if the sniffed chunk validates (allowing a split tail char).
        // The chunk can be pure ASCII while GBK bytes appear later, so a
        // UTF-8 parse failure retries as GBK rather than erroring out.
        let utf8_ok = match std::str::from_utf8(&head) {
            Ok(_) => true,
            Err(e) => e.error_len().is_none() && e.valid_up_to() > 0,
        };
        if utf8_ok {
            file.seek(SeekFrom::Start(0)).map_err(|e| e.to_string())?;
            match parse_csv_records_delim(BufReader::new(file), delimiter) {
                Ok(parsed) => (parsed, "UTF-8".to_string()),
                Err(_) => (decode_gbk(&mut warnings)?, "GBK".to_string()),
            }
        } else {
            (decode_gbk(&mut warnings)?, "GBK".to_string())
        }
    };

    let display_rows = parsed.total_rows.clamp(30, MAX_EDIT_ROWS);
    let display_cols = parsed.total_cols.clamp(12, MAX_EDIT_COLS);
    let name = path
        .file_stem()
        .and_then(|s| s.to_str())
        .filter(|s| validate_sheet_name(s).is_ok())
        .unwrap_or("Sheet1")
        .to_string();

    let notice = if parsed.truncated || parsed.truncated_cols {
        Some(format!(
            "已按 {} 编码识别，当前仅加载前 {} 行 × {} 列（共 {} 行 × {} 列）。保存会丢弃未加载部分，保存前会再次确认。",
            encoding, MAX_EDIT_ROWS, MAX_EDIT_COLS, parsed.total_rows, parsed.total_cols
        ))
    } else {
        None
    };

    Ok(SpreadsheetData {
        path: Some(path.to_string_lossy().into_owned()),
        file_name: extract_file_name(path),
        format: "csv".to_string(),
        encoding: Some(encoding),
        sheets: vec![SheetData {
            name,
            rows: display_rows,
            cols: display_cols,
            col_widths: vec![120.0; display_cols],
            row_heights: Vec::new(),
            cells: parsed.cells,
            merges: Vec::new(),
            print_area: None,
            page_setup: None,
            total_rows: parsed.total_rows,
            truncated: parsed.truncated,
            total_cols: parsed.total_cols,
            truncated_cols: parsed.truncated_cols,
            cells_incomplete: false,
            merges_incomplete: false,
        }],
        read_only_original: false,
        notice,
        file_modified_ms: file_modified_ms(path),
        warnings,
        load_incomplete: false,
        default_font_family: None,
        default_font_size: None,
        col_width_mdw: None,
    })
}

fn open_spreadsheet_inner(path: String) -> Result<SpreadsheetData, String> {
    let path = validate_path_with_ext(&path, &["xlsx", "xlsm", "xls", "csv"])?;
    check_existing_file(&path, MAX_FILE_BYTES)?;
    match extension_of(&path).as_str() {
        "xlsx" => open_xlsx(&path, false),
        "xlsm" => open_xlsx(&path, true),
        "xls" => open_xls(&path),
        "csv" => open_csv(&path),
        other => Err(format!("不支持的表格格式: .{}", other)),
    }
}

#[tauri::command]
pub async fn open_spreadsheet(path: String) -> Result<SpreadsheetData, String> {
    run_blocking(move || open_spreadsheet_inner(path)).await
}

#[tauri::command]
pub fn create_spreadsheet() -> SpreadsheetData {
    SpreadsheetData {
        path: None,
        file_name: "新建表格.xlsx".to_string(),
        format: "xlsx".to_string(),
        encoding: None,
        sheets: vec![blank_sheet("Sheet1")],
        read_only_original: false,
        notice: None,
        file_modified_ms: None,
        warnings: Vec::new(),
        load_incomplete: false,
        default_font_family: Some("等线".to_string()),
        default_font_size: Some(11.0),
        col_width_mdw: Some(DEFAULT_COL_WIDTH_MDW),
    }
}

fn apply_style_to_cell(cell: &mut umya_spreadsheet::Cell, style: &CellStyle) {
    let st = cell.get_style_mut();
    // Always write bold/italic so *removing* them in the editor actually
    // clears them in a preserved workbook (previously the font block was
    // skipped when both were false and the old formatting survived).
    {
        let font = st.get_font_mut();
        font.set_bold(style.bold);
        font.set_italic(style.italic);
        if let Some(ref fname) = style.font_family {
            let trimmed = fname.trim();
            if !trimmed.is_empty() {
                font.set_name(trimmed);
            }
        }
        if let Some(sz) = style.font_size {
            if sz.is_finite() && (4.0..=96.0).contains(&sz) {
                font.set_size(sz);
            }
        }
        if let Some(ref c) = style.color {
            font.get_color_mut().set_argb(to_argb(c));
        }
    }
    if let Some(ref align) = style.align {
        let h = match align.as_str() {
            "center" => HorizontalAlignmentValues::Center,
            "right" => HorizontalAlignmentValues::Right,
            _ => HorizontalAlignmentValues::Left,
        };
        st.get_alignment_mut().set_horizontal(h);
    }
    if let Some(ref v_align) = style.v_align {
        let v = match v_align.as_str() {
            "top" => VerticalAlignmentValues::Top,
            "middle" => VerticalAlignmentValues::Center,
            _ => VerticalAlignmentValues::Bottom,
        };
        st.get_alignment_mut().set_vertical(v);
    }
    if style.wrap_text || st.get_alignment().is_some() {
        st.get_alignment_mut().set_wrap_text(style.wrap_text);
    }
    if let Some(ref bg) = style.bg_color {
        st.set_background_color(to_argb(bg));
    }
    match style.borders {
        Some(ref b) => {
            let borders = st.get_borders_mut();
            write_border_side(borders.get_top_border_mut(), b.top.as_ref());
            write_border_side(borders.get_right_border_mut(), b.right.as_ref());
            write_border_side(borders.get_bottom_border_mut(), b.bottom.as_ref());
            write_border_side(borders.get_left_border_mut(), b.left.as_ref());
        }
        None if st.get_borders().is_some() => {
            let borders = st.get_borders_mut();
            write_border_side(borders.get_top_border_mut(), None);
            write_border_side(borders.get_right_border_mut(), None);
            write_border_side(borders.get_bottom_border_mut(), None);
            write_border_side(borders.get_left_border_mut(), None);
        }
        None => {}
    }
}

fn clear_editable_style_on_cell(cell: &mut umya_spreadsheet::Cell) {
    let st = cell.get_style_mut();
    if st.get_font().is_some() {
        let font = st.get_font_mut();
        font.set_bold(false);
        font.set_italic(false);
    }
    if st.get_alignment().is_some() {
        st.get_alignment_mut().set_wrap_text(false);
    }
    if st.get_borders().is_some() {
        let borders = st.get_borders_mut();
        write_border_side(borders.get_top_border_mut(), None);
        write_border_side(borders.get_right_border_mut(), None);
        write_border_side(borders.get_bottom_border_mut(), None);
        write_border_side(borders.get_left_border_mut(), None);
    }
}

/// Validate everything the frontend sent before touching disk.
fn validate_save_request(req: &SaveSpreadsheetRequest) -> Result<(), String> {
    if req.sheets.is_empty() {
        return Err("没有可保存的工作表".to_string());
    }
    if req.sheets.len() > MAX_SHEETS {
        return Err(format!("工作表数量超过上限 {}", MAX_SHEETS));
    }
    let mut names: HashSet<String> = HashSet::new();
    let mut total_cells = 0usize;
    for sheet in &req.sheets {
        validate_sheet_name(&sheet.name)?;
        if !names.insert(sheet.name.trim().to_ascii_lowercase()) {
            return Err(format!("工作表名称重复: {}", sheet.name));
        }
        if sheet.rows == 0 || sheet.cols == 0 {
            return Err(format!("工作表「{}」尺寸不合法", sheet.name));
        }
        if sheet.col_widths.len() > 1000 {
            return Err(format!("工作表「{}」列宽数据过多", sheet.name));
        }
        if sheet.rows > MAX_EDIT_ROWS || sheet.cols > MAX_EDIT_COLS {
            return Err(format!(
                "工作表「{}」尺寸 {}×{} 超过可编辑上限 {}×{}",
                sheet.name, sheet.rows, sheet.cols, MAX_EDIT_ROWS, MAX_EDIT_COLS
            ));
        }
        if sheet.merges.len() > MAX_MERGES_PER_SHEET {
            return Err(format!("工作表「{}」合并区域过多", sheet.name));
        }
        for m in &sheet.merges {
            if m.start_row > m.end_row
                || m.start_col > m.end_col
                || m.end_row >= MAX_EDIT_ROWS
                || m.end_col >= MAX_EDIT_COLS
            {
                return Err(format!("工作表「{}」存在不合法的合并区域", sheet.name));
            }
        }
        if let Some(ref pa) = sheet.print_area {
            if pa.start_row > pa.end_row
                || pa.start_col > pa.end_col
                || pa.end_row >= MAX_EDIT_ROWS
                || pa.end_col >= MAX_EDIT_COLS
            {
                return Err(format!("工作表「{}」存在不合法的打印区域", sheet.name));
            }
        }
        // Merge overlap check (sorted sweep on rows, pairwise within band).
        let mut merges: Vec<&MergeRange> = sheet.merges.iter().collect();
        merges.sort_by_key(|m| (m.start_row, m.start_col));
        for i in 0..merges.len() {
            for j in (i + 1)..merges.len() {
                if merges[j].start_row > merges[i].end_row {
                    break;
                }
                let (a, b) = (merges[i], merges[j]);
                if a.start_col <= b.end_col && b.start_col <= a.end_col {
                    return Err(format!("工作表「{}」存在重叠的合并区域", sheet.name));
                }
            }
        }
        let mut seen_coords: HashSet<(usize, usize)> = HashSet::new();
        for entry in &sheet.cells {
            total_cells += 1;
            if total_cells > MAX_CELLS_TOTAL {
                return Err("单元格数量超过上限".to_string());
            }
            if entry.row >= MAX_EDIT_ROWS || entry.col >= MAX_EDIT_COLS {
                return Err(format!(
                    "单元格坐标超出范围: 第 {} 行第 {} 列",
                    entry.row + 1,
                    entry.col + 1
                ));
            }
            if !seen_coords.insert((entry.row, entry.col)) {
                return Err(format!(
                    "单元格坐标重复: 第 {} 行第 {} 列",
                    entry.row + 1,
                    entry.col + 1
                ));
            }
            if entry.value.chars().count() > MAX_CELL_TEXT_CHARS {
                return Err(format!(
                    "单元格（第 {} 行第 {} 列）文本超过 Excel 上限 {} 字",
                    entry.row + 1,
                    entry.col + 1,
                    MAX_CELL_TEXT_CHARS
                ));
            }
            if let Some(formula) = &entry.formula {
                if formula.chars().count() > 8192 {
                    return Err("公式过长".to_string());
                }
                // Note: '[' is deliberately allowed — structured table
                // references (Table1[Amount]) are ordinary formulas, and
                // external-workbook references in a file the user already
                // has must not block saving an unrelated edit. Excel
                // itself prompts before updating external/DDE links.
            }
            if let Some(style) = &entry.style {
                if let Some(ref fname) = style.font_family {
                    if fname.chars().count() > 128 {
                        return Err("字体名称过长".to_string());
                    }
                }
                if let Some(color) = &style.color {
                    validate_color(color, "文字")?;
                }
                if let Some(bg) = &style.bg_color {
                    validate_color(bg, "背景")?;
                }
                if let Some(align) = &style.align {
                    if !matches!(align.as_str(), "left" | "center" | "right") {
                        return Err(format!("不合法的对齐方式: {}", align));
                    }
                }
                if let Some(v_align) = &style.v_align {
                    if !matches!(v_align.as_str(), "top" | "middle" | "bottom") {
                        return Err(format!("不合法的垂直对齐方式: {}", v_align));
                    }
                }
                if let Some(borders) = &style.borders {
                    for side in [
                        &borders.top,
                        &borders.right,
                        &borders.bottom,
                        &borders.left,
                    ]
                    .into_iter()
                    .flatten()
                    {
                        if !matches!(
                            side.style.as_str(),
                            "thin" | "medium" | "thick" | "dashed" | "dotted" | "double"
                        ) {
                            return Err(format!("不合法的边框样式: {}", side.style));
                        }
                        if let Some(color) = &side.color {
                            validate_color(color, "边框")?;
                        }
                    }
                }
                if let Some(sz) = style.font_size {
                    if !sz.is_finite() || !(4.0..=96.0).contains(&sz) {
                        return Err("字号超出范围".to_string());
                    }
                }
            }
        }
        for w in &sheet.col_widths {
            if !w.is_finite() || *w < 0.0 || *w > 2000.0 {
                return Err("列宽数值不合法".to_string());
            }
        }
        if sheet.row_heights.len() > MAX_EDIT_ROWS {
            return Err(format!("工作表「{}」行高数量过多", sheet.name));
        }
        for h in &sheet.row_heights {
            if !h.is_finite() || *h < 0.0 || *h > 1000.0 {
                return Err("行高数值不合法".to_string());
            }
        }
    }
    Ok(())
}

/// True for a canonical decimal literal that round-trips through f64
/// without losing identity: no leading zeros ("00123" is an ID, not 123),
/// at most 15 significant digits (18-digit ID numbers / bank cards stay
/// text instead of becoming 1.1e17), no leading '+' or bare '.' forms.
fn is_canonical_number(value: &str) -> bool {
    let v = value.strip_prefix('-').unwrap_or(value);
    if v.is_empty() || v.starts_with('+') {
        return false;
    }
    let (mantissa, exp) = match v.split_once(['e', 'E']) {
        Some((m, e)) => (m, Some(e)),
        None => (v, None),
    };
    if let Some(e) = exp {
        let e = e.strip_prefix(['-', '+']).unwrap_or(e);
        if e.is_empty() || !e.chars().all(|c| c.is_ascii_digit()) {
            return false;
        }
    }
    let (int_part, frac_part) = match mantissa.split_once('.') {
        Some((i, f)) => (i, Some(f)),
        None => (mantissa, None),
    };
    if int_part.is_empty() || !int_part.chars().all(|c| c.is_ascii_digit()) {
        return false;
    }
    if int_part.len() > 1 && int_part.starts_with('0') {
        return false;
    }
    if let Some(f) = frac_part {
        if f.is_empty() || !f.chars().all(|c| c.is_ascii_digit()) {
            return false;
        }
    }
    let significant = format!("{}{}", int_part, frac_part.unwrap_or(""))
        .trim_start_matches('0')
        .trim_end_matches('0')
        .len();
    significant <= 15 && int_part.len() <= 15
}

/// Write a text cell preserving its identity: canonical numbers and
/// TRUE/FALSE become typed values (so SUM works), everything else —
/// leading-zero codes, long ID numbers, dates, formula-looking text —
/// stays a string exactly as shown.
fn set_cell_text(cell: &mut umya_spreadsheet::Cell, value: String) {
    if value.is_empty() {
        cell.set_value(value);
    } else if looks_like_formula_text(&value) {
        cell.set_value_string(value);
    } else if is_canonical_number(&value) || value == "TRUE" || value == "FALSE" {
        cell.set_value(value);
    } else {
        cell.set_value_string(value);
    }
}

fn save_as_xlsx(req: &SaveSpreadsheetRequest, target: &Path) -> Result<Vec<String>, String> {
    let warnings: Vec<String> = Vec::new();

    let (mut book, date1904) = if req.preserve_original {
        // Preserve mode must never silently fall back to an empty workbook:
        // that would overwrite the user's file with only the visible view.
        let src_raw = req
            .source_path
            .as_deref()
            .ok_or_else(|| "原位保存缺少源文件路径，已中止保存".to_string())?;
        let src = validate_path_with_ext(src_raw, &["xlsx", "xlsm"])?;
        check_existing_file(&src, MAX_FILE_BYTES)
            .map_err(|e| format!("原位保存读取源文件失败，已中止保存（未改动原文件）: {}", e))?;
        validate_zip_package(&src)
            .map_err(|e| format!("源文件校验失败，已中止保存（未改动原文件）: {}", e))?;
        let is_1904 = read_xlsx_is_date1904(&src);
        let b = reader::xlsx::read(&src).map_err(|e| {
            format!("读取源 .xlsx 失败，已中止保存（未改动原文件）: {}", e)
        })?;
        (b, is_1904)
    } else {
        (umya_spreadsheet::new_file_empty_worksheet(), false)
    };

    let save_mdw = if req.preserve_original {
        req.col_width_mdw
            .filter(|m| m.is_finite() && (4.0..=16.0).contains(m))
            .unwrap_or_else(|| {
                if let Some(src_raw) = req.source_path.as_deref() {
                    let (df, ds) = read_xlsx_normal_font(Path::new(src_raw));
                    if df.is_some() || ds.is_some() {
                        return compute_col_width_mdw(df.as_deref(), ds);
                    }
                }
                DEFAULT_COL_WIDTH_MDW
            })
    } else {
        DEFAULT_COL_WIDTH_MDW
    };

    let mut warnings = warnings;
    if req.preserve_original {
        warnings.extend(reconcile_sheets(&mut book, &req.sheets)?);
    }

    for (idx, sheet_data) in req.sheets.iter().enumerate() {
        let ws = if book.get_sheet_by_name(&sheet_data.name).is_some() {
            book.get_sheet_by_name_mut(&sheet_data.name)
                .ok_or_else(|| "工作表访问失败".to_string())?
        } else if !req.preserve_original && idx == 0 && book.get_sheet_count() > 0 {
            let first = book
                .get_sheet_mut(&0)
                .ok_or_else(|| "新建工作簿缺少默认工作表".to_string())?;
            first.set_name(sheet_data.name.trim());
            first
        } else {
            book.new_sheet(sheet_data.name.trim())
                .map_err(|e| format!("创建工作表失败: {}", e))?
        };

        let mut incoming_map: HashMap<(u32, u32), &CellEntry> = HashMap::new();
        for entry in &sheet_data.cells {
            let col = u32::try_from(entry.col.checked_add(1).ok_or("列坐标溢出")?)
                .map_err(|_| "列坐标溢出".to_string())?;
            let row = u32::try_from(entry.row.checked_add(1).ok_or("行坐标溢出")?)
                .map_err(|_| "行坐标溢出".to_string())?;
            incoming_map.insert((col, row), entry);
        }

        if req.preserve_original && !sheet_data.cells_incomplete {
            // Clear only inside the loaded view; content beyond the
            // truncation boundary stays untouched in the original book.
            // When cells were omitted by the count cap, absence does not
            // mean deletion, so clearing is skipped entirely.
            let existing_coords: Vec<(u32, u32)> = ws
                .get_cell_collection()
                .iter()
                .map(|c| {
                    let co = c.get_coordinate();
                    (*co.get_col_num(), *co.get_row_num())
                })
                .filter(|&(c, r)| {
                    (r as usize) <= sheet_data.rows.min(MAX_EDIT_ROWS)
                        && (c as usize) <= sheet_data.cols.min(MAX_EDIT_COLS)
                })
                .collect();
            for (c, r) in existing_coords {
                if !incoming_map.contains_key(&(c, r)) {
                    // Remove outright so value, formula and style all go;
                    // set_value("") would leave the old style behind.
                    ws.remove_cell((c, r));
                }
            }
        }

        let orig_default_px = width_units_to_px_mdw(
            *ws.get_sheet_format_properties().get_default_column_width(),
            save_mdw,
        )
        .unwrap_or(DEFAULT_XLSX_COL_WIDTH_PX);
        let edited_col_count = sheet_data.col_widths.len().min(MAX_EDIT_COLS) as u32;
        if edited_col_count > 0 {
            dedup_column_dimensions(ws, edited_col_count);
        }
        for (c_idx, w_px) in sheet_data.col_widths.iter().enumerate().take(MAX_EDIT_COLS) {
            let col_num = (c_idx + 1) as u32;
            if *w_px > 12.0 {
                // Skip emitting redundant customWidth entries for untouched blank
                // columns still sitting at the sheet default width.
                if req.preserve_original
                    && ws.get_column_dimension_by_number(&col_num).is_none()
                    && (*w_px - orig_default_px).abs() <= 0.5
                {
                    continue;
                }
                let excel_w = px_to_width_units_mdw(*w_px, save_mdw);
                let col_dim = ws.get_column_dimension_by_number_mut(&col_num);
                col_dim.set_width(excel_w);
                col_dim.set_auto_width(false);
                col_dim.set_best_fit(false);
            }
        }

        let default_row_pt = {
            let d = *ws.get_sheet_format_properties().get_default_row_height();
            if d > 0.0 { d } else { 15.0 }
        };
        if req.preserve_original {
            let loaded_rows = sheet_data.rows.min(MAX_EDIT_ROWS) as u32;
            let row_nums_to_clear: Vec<u32> = ws
                .get_row_dimensions()
                .iter()
                .filter_map(|rd| {
                    let rn = *rd.get_row_num();
                    let idx = rn.checked_sub(1)? as usize;
                    if rn <= loaded_rows && *rd.get_custom_height() {
                        let desired = sheet_data.row_heights.get(idx).copied().unwrap_or(0.0);
                        if desired <= 0.0 {
                            return Some(rn);
                        }
                    }
                    None
                })
                .collect();
            for rn in row_nums_to_clear {
                let row_dim = ws.get_row_dimension_mut(&rn);
                row_dim.set_height(default_row_pt);
                // `Row::set_height` flips custom_height back to true, so clear afterwards.
                row_dim.set_custom_height(false);
            }
        }
        for (r_idx, h_px) in sheet_data.row_heights.iter().enumerate().take(MAX_EDIT_ROWS) {
            if *h_px > 0.0 {
                let row_num = (r_idx + 1) as u32;
                let pt = ((*h_px / ROW_HEIGHT_PX_PER_PT).clamp(10.0, 600.0) * 100.0).round() / 100.0;
                if req.preserve_original {
                    if let Some(existing) = ws.get_row_dimension(&row_num) {
                        if (*existing.get_height() - pt).abs() <= 0.5 && *existing.get_custom_height() {
                            continue;
                        }
                    }
                }
                ws.get_row_dimension_mut(&row_num).set_height(pt);
            }
        }

        for entry in &sheet_data.cells {
            let col_num = (entry.col + 1) as u32;
            let row_num = (entry.row + 1) as u32;
            let cell = ws.get_cell_mut((col_num, row_num));
            let (clean_value, _) = sanitize_xml_text(&entry.value);

            let orig_is_date = cell.get_style().get_number_format().is_some_and(|nf| {
                is_date_or_time_format(*nf.get_number_format_id(), nf.get_format_code())
            });
            let tagged_date = entry.num_fmt.as_deref().is_some_and(|tag| {
                if let Some(id_str) = tag.strip_prefix("id:") {
                    id_str
                        .parse::<u32>()
                        .is_ok_and(|id| is_date_or_time_format(id, ""))
                } else {
                    is_date_or_time_format(0, tag)
                }
            });

            match &entry.formula {
                Some(formula) => {
                    let f = formula.trim().trim_start_matches('=');
                    if f.is_empty() {
                        set_cell_text(cell, clean_value);
                    } else {
                        let (clean_formula, _) = sanitize_xml_text(f);
                        cell.set_formula(clean_formula);
                        // Keep the cached result so other readers show a value.
                        if !clean_value.is_empty() && clean_value != *formula {
                            cell.set_formula_result_default(clean_value);
                        }
                    }
                }
                None => {
                    if (orig_is_date || tagged_date) && !clean_value.is_empty() {
                        if let Some(serial) = parse_date_string_to_serial(&clean_value, date1904) {
                            cell.set_value_number(serial);
                            if !orig_is_date {
                                let code = match entry.num_fmt.as_deref() {
                                    Some(tag) if !tag.starts_with("id:") && !tag.is_empty() => tag,
                                    _ => "yyyy/m/d",
                                };
                                cell.get_style_mut()
                                    .get_number_format_mut()
                                    .set_format_code(code);
                            }
                        } else {
                            set_cell_text(cell, clean_value);
                        }
                    } else {
                        set_cell_text(cell, clean_value);
                    }
                }
            }

            if let Some(ref st) = entry.style {
                apply_style_to_cell(cell, st);
            } else if req.preserve_original {
                clear_editable_style_on_cell(cell);
            }
        }

        // Propagate merged root cell borders to outer sub-cells so standard
        // Excel/WPS readers display the full perimeter of merged cells.
        for m in &sheet_data.merges {
            let root_col = (m.start_col + 1) as u32;
            let root_row = (m.start_row + 1) as u32;
            if let Some(root_entry) = incoming_map.get(&(root_col, root_row)) {
                let root_borders = root_entry
                    .style
                    .as_ref()
                    .and_then(|s| s.borders.clone());
                let (top_side, right_side, bottom_side, left_side) = match root_borders {
                    Some(b) => (b.top, b.right, b.bottom, b.left),
                    None => (None, None, None, None),
                };
                if !req.preserve_original
                    && top_side.is_none()
                    && right_side.is_none()
                    && bottom_side.is_none()
                    && left_side.is_none()
                {
                    continue;
                }
                for c in m.start_col..=m.end_col {
                    let c_num = (c + 1) as u32;
                    let top_cell = ws.get_cell_mut((c_num, root_row));
                    write_border_side(
                        top_cell.get_style_mut().get_borders_mut().get_top_border_mut(),
                        top_side.as_ref(),
                    );
                    let bot_cell = ws.get_cell_mut((c_num, (m.end_row + 1) as u32));
                    write_border_side(
                        bot_cell.get_style_mut().get_borders_mut().get_bottom_border_mut(),
                        bottom_side.as_ref(),
                    );
                }
                for r in m.start_row..=m.end_row {
                    let r_num = (r + 1) as u32;
                    let left_cell = ws.get_cell_mut((root_col, r_num));
                    write_border_side(
                        left_cell.get_style_mut().get_borders_mut().get_left_border_mut(),
                        left_side.as_ref(),
                    );
                    let right_cell = ws.get_cell_mut(((m.end_col + 1) as u32, r_num));
                    write_border_side(
                        right_cell.get_style_mut().get_borders_mut().get_right_border_mut(),
                        right_side.as_ref(),
                    );
                }
            }
        }

        // Merges inside the loaded view are authoritative from the
        // frontend. In preserve mode, merges that lie (partly) beyond the
        // loaded view were never shown and must be retained, and when the
        // merge list was incomplete on load it is left entirely alone.
        if req.preserve_original && sheet_data.merges_incomplete {
            warnings.push(format!(
                "工作表「{}」的合并区域未完整加载，原位保存已保留原合并区域不变。",
                sheet_data.name
            ));
        } else {
            let retained: Vec<MergeRange> = if req.preserve_original {
                ws.get_merge_cells()
                    .iter()
                    .filter_map(|m| parse_merge_range(&m.get_range()))
                    .filter(|m| {
                        m.start_row >= sheet_data.rows
                            || m.start_col >= sheet_data.cols
                            || m.end_row >= MAX_EDIT_ROWS
                            || m.end_col >= MAX_EDIT_COLS
                    })
                    .filter(|m| {
                        !sheet_data.merges.iter().any(|o| {
                            m.start_row <= o.end_row
                                && o.start_row <= m.end_row
                                && m.start_col <= o.end_col
                                && o.start_col <= m.end_col
                        })
                    })
                    .collect()
            } else {
                Vec::new()
            };
            ws.get_merge_cells_mut().clear();
            for m in sheet_data.merges.iter().chain(retained.iter()) {
                if m.start_row == m.end_row && m.start_col == m.end_col {
                    continue; // single-cell "merge" is invalid in Excel
                }
            let range_str = format!(
                "{}{}:{}{}",
                col_index_to_letters(m.start_col),
                m.start_row + 1,
                col_index_to_letters(m.end_col),
                m.end_row + 1
            );
                ws.add_merge_cells(range_str);
            }
        }

        // Persist or clear _xlnm.Print_Area for this sheet.
        let sheet_local_id = book
            .get_sheet_collection()
            .iter()
            .position(|s| s.get_name() == sheet_data.name.trim())
            .unwrap_or(idx) as u32;
        book.get_defined_names_mut().retain(|dn| {
            !(dn.get_name().eq_ignore_ascii_case("_xlnm.Print_Area")
                && ((dn.has_local_sheet_id() && *dn.get_local_sheet_id() == sheet_local_id)
                    || parse_print_area_address(&dn.get_address(), sheet_data.name.trim(), 1, 1)
                        .is_some()))
        });
        if let Some(ws_mut) = book.get_sheet_by_name_mut(sheet_data.name.trim()) {
            ws_mut
                .get_defined_names_mut()
                .retain(|dn| !dn.get_name().eq_ignore_ascii_case("_xlnm.Print_Area"));
            if let Some(ref pa) = sheet_data.print_area {
                let escaped = sheet_data.name.trim().replace('\'', "''");
                let addr = format!(
                    "'{}'!${}${}:${}${}",
                    escaped,
                    col_index_to_letters(pa.start_col),
                    pa.start_row + 1,
                    col_index_to_letters(pa.end_col),
                    pa.end_row + 1
                );
                let _ = ws_mut.add_defined_name("_xlnm.Print_Area", &addr);
                if let Some(dn) = ws_mut.get_defined_names_mut().last_mut() {
                    dn.set_local_sheet_id(sheet_local_id);
                }
            }
        }
    }

    let (mut tmp_guard, tmp_file) = TempFileGuard::create_next_to(target, "xlsx")?;
    drop(tmp_file);
    writer::xlsx::write(&book, &tmp_guard.path)
        .map_err(|e| format!("写入临时 .xlsx 文件失败: {}", e))?;
    if let Some(w) = atomic_replace(&tmp_guard.path, target)? {
        warnings.push(w);
    }
    tmp_guard.disarm();
    Ok(warnings)
}

/// Make the preserved workbook's sheet set match the frontend's list:
/// index-aligned rename detection, add missing, remove deleted.
fn reconcile_sheets(book: &mut Spreadsheet, incoming: &[SheetData]) -> Result<Vec<String>, String> {
    let mut warnings = Vec::new();
    let incoming_names: HashSet<String> = incoming
        .iter()
        .map(|s| s.name.trim().to_ascii_lowercase())
        .collect();

    // Rename detection is only unambiguous for a pure rename: same sheet
    // count, exactly one old name gone and exactly one new name added.
    // Index-aligned guessing misfires on delete+add (the deleted sheet's
    // beyond-view content would resurrect inside the "new" sheet) and on
    // rename+add/delete, so those fall through to remove + create.
    let existing_names: Vec<String> = book
        .get_sheet_collection()
        .iter()
        .map(|ws| ws.get_name().to_string())
        .collect();
    if existing_names.len() == incoming.len() {
        let removed: Vec<&String> = existing_names
            .iter()
            .filter(|n| !incoming.iter().any(|s| s.name.trim() == n.as_str()))
            .collect();
        let added: Vec<&SheetData> = incoming
            .iter()
            .filter(|s| !existing_names.iter().any(|n| n == s.name.trim()))
            .collect();
        if removed.len() == 1 && added.len() == 1 {
            let old_name = removed[0].clone();
            let new_name = added[0].name.trim().to_string();
            // A case-only rename has the same lower-cased name; anything
            // else must not collide with a surviving sheet.
            if !incoming_names.contains(&old_name.to_ascii_lowercase())
                || old_name.eq_ignore_ascii_case(&new_name)
            {
                if let Some(idx) = existing_names.iter().position(|n| n == &old_name) {
                    if let Some(ws) = book.get_sheet_mut(&idx) {
                        ws.set_name(&new_name);
                    }
                }
            }
        }
    }

    // Remove sheets the user deleted (not in the incoming list). Never
    // delete when the workbook had more sheets than we load: the missing
    // ones may simply be unloaded, not deleted.
    if book.get_sheet_count() > MAX_SHEETS {
        warnings.push(format!(
            "工作簿工作表超过 {} 个，未加载的工作表已原样保留。",
            MAX_SHEETS
        ));
        return Ok(warnings);
    }
    let existing: Vec<String> = book
        .get_sheet_collection()
        .iter()
        .map(|ws| ws.get_name().to_string())
        .collect();
    for name in existing {
        if !incoming_names.contains(&name.to_ascii_lowercase()) {
            if book.get_sheet_count() <= 1 {
                break;
            }
            book.remove_sheet_by_name(&name)
                .map_err(|e| format!("删除工作表「{}」失败: {}", name, e))?;
        }
    }
    Ok(warnings)
}

fn save_as_csv(req: &SaveSpreadsheetRequest, target: &Path) -> Result<Vec<String>, String> {
    let mut warnings: Vec<String> = Vec::new();
    let sheet = req
        .sheets
        .first()
        .ok_or_else(|| "没有可保存的工作表".to_string())?;
    let has_custom_widths = sheet.col_widths.iter().any(|w| {
        (*w - DEFAULT_CSV_COL_WIDTH_PX).abs() > 1.0 && (*w - DEFAULT_XLSX_COL_WIDTH_PX).abs() > 1.0
    });
    if has_custom_widths {
        warnings.push(
            "CSV 纯文本格式不支持保存列宽与单元格样式；如需保留列宽，请点击「另存为」保存为 .xlsx 格式。"
                .to_string(),
        );
    }

    let mut max_row = 0usize;
    let mut max_col = 0usize;
    let mut map: HashMap<(usize, usize), &str> = HashMap::new();
    for entry in &sheet.cells {
        if !entry.value.is_empty() || entry.formula.is_some() {
            max_row = max_row.max(entry.row.checked_add(1).ok_or("行坐标溢出")?);
            max_col = max_col.max(entry.col.checked_add(1).ok_or("列坐标溢出")?);
            // Export the computed/cached value, never the formula text.
            let value = if entry.formula.is_some()
                && (entry.value.is_empty() || entry.value.starts_with('='))
            {
                ""
            } else {
                entry.value.as_str()
            };
            map.insert((entry.row, entry.col), value);
        }
    }
    if max_row.checked_mul(max_col).is_none_or(|n| n > MAX_CELLS_TOTAL) {
        return Err("CSV 导出范围过大".to_string());
    }

    let mut out_bytes = Vec::new();
    {
        let mut wtr = csv::Writer::from_writer(&mut out_bytes);
        for r in 0..max_row {
            let mut row_vals = Vec::with_capacity(max_col);
            for c in 0..max_col {
                let raw = *map.get(&(r, c)).unwrap_or(&"");
                row_vals.push(escape_csv_cell(raw));
            }
            wtr.write_record(&row_vals)
                .map_err(|e| format!("序列化 CSV 失败: {}", e))?;
        }
        wtr.flush().map_err(|e| format!("刷新 CSV 失败: {}", e))?;
    }

    if let Some(enc) = req.encoding.as_deref() {
        if !matches!(enc, "UTF-8" | "GBK" | "GB18030" | "UTF-16LE" | "UTF-16BE") {
            return Err(format!("不支持的 CSV 编码: {}", enc));
        }
    }
    let utf8_str = String::from_utf8_lossy(&out_bytes);
    let final_bytes: Vec<u8> = match req.encoding.as_deref() {
        Some("GBK") | Some("GB18030") => {
            let (encoded, _, had_errors) = GB18030.encode(&utf8_str);
            if had_errors {
                warnings.push(
                    "部分字符无法用 GBK 编码，已用 ? 代替；如需完整保留请另存为 UTF-8 CSV 或 .xlsx。"
                        .to_string(),
                );
            }
            encoded.into_owned()
        }
        Some(enc) if enc.starts_with("UTF-16") => {
            let mut b = vec![0xFF, 0xFE];
            for unit in utf8_str.encode_utf16() {
                b.extend_from_slice(&unit.to_le_bytes());
            }
            b
        }
        _ => {
            let mut b = vec![0xEF, 0xBB, 0xBF];
            b.extend_from_slice(utf8_str.as_bytes());
            b
        }
    };

    let (mut tmp_guard, mut tmp_file) = TempFileGuard::create_next_to(target, "csv")?;
    tmp_file
        .write_all(&final_bytes)
        .map_err(|e| format!("写入 CSV 文件失败: {}", e))?;
    tmp_file.sync_all().map_err(|e| format!("同步 CSV 失败: {}", e))?;
    drop(tmp_file);
    if let Some(w) = atomic_replace(&tmp_guard.path, target)? {
        warnings.push(w);
    }
    tmp_guard.disarm();
    Ok(warnings)
}

fn save_spreadsheet_inner(req: SaveSpreadsheetRequest) -> Result<SaveResult, String> {
    let target = validate_path_with_ext(&req.target_path, &["xlsx", "csv"])?;
    let ext = extension_of(&target);
    let format = req.format.to_ascii_lowercase();
    if format != ext {
        return Err(format!(
            "保存格式（{}）与目标文件扩展名（.{}）不一致，已中止保存",
            format, ext
        ));
    }
    validate_save_request(&req)?;
    check_not_externally_modified(&target, req.expected_modified_ms, req.force_overwrite)?;

    let any_truncated = req
        .sheets
        .iter()
        .any(|s| s.truncated || s.truncated_cols);
    // In preserve mode the unloaded tail stays in the original book, so no
    // data is lost; every other path would silently drop it.
    let truncation_loses_data =
        (any_truncated || req.load_incomplete) && !(req.preserve_original && ext == "xlsx");
    if truncation_loses_data && !req.allow_truncated {
        return Err(
            "TRUNCATED_CONFIRM: 该表格打开时只加载了部分行/列，这样保存会丢弃未加载的内容。"
                .to_string(),
        );
    }
    if ext == "csv" && req.sheets.len() > 1 && !req.allow_multi_sheet_csv {
        return Err(format!(
            "MULTI_SHEET_CSV_CONFIRM: CSV 只能保存一个工作表，当前共有 {} 个，其余工作表内容不会写入。",
            req.sheets.len()
        ));
    }

    let warnings = match ext.as_str() {
        "csv" => save_as_csv(&req, &target)?,
        _ => save_as_xlsx(&req, &target)?,
    };

    Ok(SaveResult {
        path: target.to_string_lossy().into_owned(),
        file_modified_ms: file_modified_ms(&target),
        warnings,
    })
}

#[tauri::command]
pub async fn save_spreadsheet(req: SaveSpreadsheetRequest) -> Result<SaveResult, String> {
    run_blocking(move || save_spreadsheet_inner(req)).await
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::commands::common::unique_test_dir;
    use std::fs;

    fn sheet_with(cells: Vec<CellEntry>) -> SheetData {
        SheetData {
            name: "销售汇总".to_string(),
            rows: 30,
            cols: 12,
            col_widths: vec![120.0; 12],
            row_heights: Vec::new(),
            cells,
            merges: Vec::new(),
            print_area: None,
            page_setup: None,
            total_rows: 3,
            truncated: false,
            total_cols: 0,
            truncated_cols: false,
            cells_incomplete: false,
            merges_incomplete: false,
        }
    }

    fn save_req(target: &Path, sheets: Vec<SheetData>) -> SaveSpreadsheetRequest {
        SaveSpreadsheetRequest {
            target_path: target.to_string_lossy().into_owned(),
            source_path: None,
            format: extension_of(target),
            encoding: None,
            sheets,
            preserve_original: false,
            allow_truncated: false,
            allow_multi_sheet_csv: false,
            expected_modified_ms: None,
            force_overwrite: false,
            load_incomplete: false,
            default_font_family: None,
            default_font_size: None,
            col_width_mdw: None,
        }
    }

    #[test]
    fn xlsx_roundtrip_works() {
        let tmp_dir = unique_test_dir("excel");
        let path = tmp_dir.join("roundtrip.xlsx");
        let sheet = sheet_with(vec![
            CellEntry {
                row: 0,
                col: 0,
                value: "项目".to_string(),
                formula: None,
                style: Some(CellStyle {
                    bold: true,
                    ..Default::default()
                }),
                num_fmt: None,
            },
            CellEntry {
                row: 1,
                col: 0,
                value: "打印机耗材".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            },
            CellEntry {
                row: 2,
                col: 1,
                value: "320".to_string(),
                formula: Some("=SUM(B2:B2)".to_string()),
                style: None,
                num_fmt: None,
            },
            // Text starting with '=' must round-trip as text, not a formula.
            CellEntry {
                row: 3,
                col: 0,
                value: "=这不是公式".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            },
        ]);

        save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("save xlsx");
        let loaded = open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open xlsx");
        assert_eq!(loaded.sheets[0].name, "销售汇总");
        assert!(loaded.sheets[0]
            .cells
            .iter()
            .any(|c| c.row == 1 && c.col == 0 && c.value == "打印机耗材"));
        assert!(loaded.sheets[0]
            .cells
            .iter()
            .any(|c| c.row == 2 && c.col == 1 && c.formula.as_deref() == Some("=SUM(B2:B2)")));
        let text_cell = loaded.sheets[0]
            .cells
            .iter()
            .find(|c| c.row == 3 && c.col == 0)
            .expect("text cell");
        assert_eq!(text_cell.value, "=这不是公式");
        assert!(text_cell.formula.is_none());
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn csv_gbk_detection_works() {
        let tmp_dir = unique_test_dir("csv");
        let path = tmp_dir.join("gbk_sample.csv");
        let (encoded, _, _) = GB18030.encode("姓名,部门\n张三,财务部\n");
        fs::write(&path, encoded.as_ref()).expect("write gbk csv");
        let loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open gbk csv");
        assert_eq!(loaded.encoding.as_deref(), Some("GBK"));
        assert!(loaded.sheets[0]
            .cells
            .iter()
            .any(|c| c.row == 1 && c.col == 1 && c.value == "财务部"));
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn csv_utf16_and_injection_escape() {
        let tmp_dir = unique_test_dir("csv16");
        let path = tmp_dir.join("utf16.csv");
        let mut bytes = vec![0xFF, 0xFE];
        for unit in "名称,值\n甲,=SUM(A1)\n".encode_utf16() {
            bytes.extend_from_slice(&unit.to_le_bytes());
        }
        fs::write(&path, &bytes).unwrap();
        let loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open utf16 csv");
        assert_eq!(loaded.encoding.as_deref(), Some("UTF-16LE"));

        let out = tmp_dir.join("out.csv");
        let sheet = sheet_with(vec![CellEntry {
            row: 0,
            col: 0,
            value: "=cmd|' /C calc'!A0".to_string(),
            formula: None,
            style: None,
            num_fmt: None,
        }]);
        save_spreadsheet_inner(save_req(&out, vec![sheet])).expect("save csv");
        let text = fs::read_to_string(&out).unwrap();
        assert!(text.contains("'=cmd"), "csv injection not escaped: {}", text);
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn save_rejects_bad_target_and_truncated() {
        let tmp_dir = unique_test_dir("guard");
        let exe = tmp_dir.join("evil.exe");
        assert!(save_spreadsheet_inner(save_req(&exe, vec![sheet_with(vec![])])).is_err());

        let csv_path = tmp_dir.join("t.csv");
        let mut sheet = sheet_with(vec![]);
        sheet.truncated = true;
        let err = save_spreadsheet_inner(save_req(&csv_path, vec![sheet])).unwrap_err();
        assert!(err.starts_with("TRUNCATED_CONFIRM"), "{}", err);

        let multi = tmp_dir.join("m.csv");
        let mut second = sheet_with(vec![]);
        second.name = "Sheet2".to_string();
        let err =
            save_spreadsheet_inner(save_req(&multi, vec![sheet_with(vec![]), second])).unwrap_err();
        assert!(err.starts_with("MULTI_SHEET_CSV_CONFIRM"), "{}", err);
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn preserve_read_failure_aborts_without_overwrite() {
        let tmp_dir = unique_test_dir("preserve");
        let target = tmp_dir.join("book.xlsx");
        save_spreadsheet_inner(save_req(&target, vec![sheet_with(vec![])])).expect("seed save");
        let before = fs::read(&target).unwrap();

        let mut req = save_req(&target, vec![sheet_with(vec![])]);
        req.preserve_original = true;
        req.source_path = Some(tmp_dir.join("missing.xlsx").to_string_lossy().into_owned());
        assert!(save_spreadsheet_inner(req).is_err());
        assert_eq!(fs::read(&target).unwrap(), before, "original must be untouched");
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn canonical_number_guard() {
        assert!(is_canonical_number("320"));
        assert!(is_canonical_number("-12.5"));
        assert!(is_canonical_number("0.001"));
        assert!(!is_canonical_number("00123"));
        assert!(!is_canonical_number("110101199001011234"));
        assert!(!is_canonical_number("+3"));
        assert!(!is_canonical_number("2026-12-25"));
        assert!(!is_canonical_number("12%"));
    }

    #[test]
    fn id_numbers_stay_text_roundtrip() {
        let tmp_dir = unique_test_dir("idnum");
        let path = tmp_dir.join("ids.xlsx");
        let sheet = sheet_with(vec![
            CellEntry {
                row: 0,
                col: 0,
                value: "110101199001011234".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            },
            CellEntry {
                row: 1,
                col: 0,
                value: "00123".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            },
            CellEntry {
                row: 2,
                col: 0,
                value: "42".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            },
        ]);
        save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("save");
        let loaded = open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open");
        let get = |r: usize| {
            loaded.sheets[0]
                .cells
                .iter()
                .find(|c| c.row == r)
                .map(|c| c.value.clone())
        };
        assert_eq!(get(0).as_deref(), Some("110101199001011234"));
        assert_eq!(get(1).as_deref(), Some("00123"));
        assert_eq!(get(2).as_deref(), Some("42"));
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn sheet_name_validation() {
        assert!(validate_sheet_name("正常表").is_ok());
        assert!(validate_sheet_name("").is_err());
        assert!(validate_sheet_name("a/b").is_err());
        assert!(validate_sheet_name(&"x".repeat(32)).is_err());
    }

    fn write_custom_xlsx(path: &Path, sheet_xml: &str) {
        use zip::write::SimpleFileOptions;
        let file = File::create(path).expect("create xlsx");
        let mut zip = zip::ZipWriter::new(file);
        let opts = SimpleFileOptions::default();
        let files = [
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
            ),
            (
                "xl/styles.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#,
            ),
            ("xl/worksheets/sheet1.xml", sheet_xml),
        ];
        for (name, content) in files {
            zip.start_file(name, opts).unwrap();
            zip.write_all(content.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
    }

    #[test]
    fn xlsx_col_width_roundtrip_wide_and_extra_cols() {
        let tmp_dir = unique_test_dir("colw_wide");
        let path = tmp_dir.join("wide.xlsx");
        let mut widths = vec![108.0; 14];
        widths[0] = 260.0;
        widths[1] = 540.0;
        widths[13] = 220.0;
        let sheet = SheetData {
            name: "宽列测试".to_string(),
            rows: 30,
            cols: 14,
            col_widths: widths,
            row_heights: Vec::new(),
            cells: vec![CellEntry {
                row: 0,
                col: 0,
                value: "标题".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            }],
            merges: Vec::new(),
            print_area: None,
            page_setup: None,
            total_rows: 1,
            truncated: false,
            total_cols: 1,
            truncated_cols: false,
            cells_incomplete: false,
            merges_incomplete: false,
        };
        save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("save");
        let loaded = open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open");
        assert!(loaded.sheets[0].cols >= 14);
        assert!((loaded.sheets[0].col_widths[0] - 260.0).abs() <= 1.0);
        assert!((loaded.sheets[0].col_widths[1] - 540.0).abs() <= 1.0);
        assert!((loaded.sheets[0].col_widths[13] - 220.0).abs() <= 1.0);
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn xlsx_preserve_save_dedups_overlapping_cols_and_updates_width() {
        let tmp_dir = unique_test_dir("colw_overlap");
        let path = tmp_dir.join("overlap.xlsx");
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="15" bestFit="1" customWidth="1"/>
    <col min="1" max="12" width="10" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1"><c r="A1"><v>1</v></c></row>
  </sheetData>
</worksheet>"#;
        write_custom_xlsx(&path, sheet_xml);

        let mut loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open overlap");
        loaded.sheets[0].col_widths[0] = 300.0;
        loaded.sheets[0].col_widths[1] = 225.0;

        let mut req = save_req(&path, loaded.sheets);
        req.preserve_original = true;
        req.source_path = Some(path.to_string_lossy().into_owned());
        save_spreadsheet_inner(req).expect("preserve save");

        // Verify raw XML has no duplicate col 1 and no bestFit="1".
        let mut archive = ZipArchive::new(File::open(&path).unwrap()).unwrap();
        let mut xml = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        let col1_count = xml.matches("min=\"1\" max=\"1\"").count();
        assert_eq!(col1_count, 1, "expected single col 1 entry in {}", xml);
        assert!(!xml.contains("bestFit=\"1\""), "bestFit should be cleared in {}", xml);

        let reopened = open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("reopen");
        assert!((reopened.sheets[0].col_widths[0] - 300.0).abs() <= 1.0);
        assert!((reopened.sheets[0].col_widths[1] - 225.0).abs() <= 1.0);
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn xlsx_fallback_reads_non_self_closing_col_tags() {
        let tmp_dir = unique_test_dir("colw_nonempty");
        let path = tmp_dir.join("nonempty.xlsx");
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="32" customWidth="1"></col>
  </cols>
  <sheetData>
    <row r="1"><c r="A1"><v>1</v></c></row>
  </sheetData>
</worksheet>"#;
        write_custom_xlsx(&path, sheet_xml);

        let loaded = open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open");
        assert!(
            (loaded.sheets[0].col_widths[0] - 229.0).abs() <= 1.0,
            "got {}",
            loaded.sheets[0].col_widths[0]
        );
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn csv_save_warns_when_col_widths_changed() {
        let tmp_dir = unique_test_dir("colw_csv");
        let path = tmp_dir.join("warn.csv");
        let mut sheet = sheet_with(vec![CellEntry {
            row: 0,
            col: 0,
            value: "测试".to_string(),
            formula: None,
            style: None,
            num_fmt: None,
        }]);
        sheet.col_widths[0] = 260.0;
        let res = save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("save csv");
        assert!(
            res.warnings
                .iter()
                .any(|w| w.contains("CSV 纯文本格式不支持保存列宽")),
            "expected warning, got {:?}",
            res.warnings
        );

        let mut default_xlsx_sheet = sheet_with(vec![CellEntry {
            row: 0,
            col: 0,
            value: "默认宽".to_string(),
            formula: None,
            style: None,
            num_fmt: None,
        }]);
        default_xlsx_sheet.col_widths = vec![DEFAULT_XLSX_COL_WIDTH_PX; 12];
        let default_res =
            save_spreadsheet_inner(save_req(&tmp_dir.join("default.csv"), vec![default_xlsx_sheet]))
                .expect("save default csv");
        assert!(
            !default_res
                .warnings
                .iter()
                .any(|w| w.contains("CSV 纯文本格式不支持保存列宽")),
            "unexpected warning for default xlsx width: {:?}",
            default_res.warnings
        );
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn date_serial_format_and_roundtrip() {
        assert_eq!(
            format_excel_serial(46361.0, 14, "", false).as_deref(),
            Some("2026/12/5")
        );
        assert_eq!(
            format_excel_serial(46387.0, 14, "", false).as_deref(),
            Some("2026/12/31")
        );
        assert_eq!(
            format_excel_serial(46361.5, 22, "", false).as_deref(),
            Some("2026/12/5 12:00")
        );
        assert_eq!(
            format_excel_serial(46361.0, 164, "yyyy-mm-dd", false).as_deref(),
            Some("2026-12-05")
        );
        assert_eq!(
            format_excel_serial(46361.0, 164, r#"yyyy"年"m"月"d"日""#, false).as_deref(),
            Some("2026年12月5日")
        );
        assert_eq!(
            parse_date_string_to_serial("2026/12/5", false),
            Some(46361.0)
        );
        assert_eq!(
            parse_date_string_to_serial("2026-12-31", false),
            Some(46387.0)
        );
        assert_eq!(parse_date_string_to_serial("2026-12月", false), None);
        assert_eq!(parse_date_string_to_serial("2026/02/30", false), None);

        // Save workbook with date serial in numFmtId=14 plus a text cell
        // carrying numFmtId=14 (must not panic!) and verify preserve roundtrip.
        let tmp_dir = unique_test_dir("excel_date");
        let path = tmp_dir.join("dates.xlsx");
        let mut sheet = sheet_with(vec![
            CellEntry {
                row: 0,
                col: 0,
                value: "2026/12/5".to_string(),
                formula: None,
                style: None,
                num_fmt: Some("id:14".to_string()),
            },
            CellEntry {
                row: 1,
                col: 0,
                value: "已完成".to_string(),
                formula: None,
                style: None,
                num_fmt: Some("id:14".to_string()),
            },
        ]);
        sheet.rows = 30;
        save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("save date");
        let mut loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open date");
        let c0 = loaded.sheets[0]
            .cells
            .iter()
            .find(|c| c.row == 0 && c.col == 0)
            .expect("date cell");
        assert_eq!(c0.value, "2026/12/5");
        assert!(c0.num_fmt.is_some());
        let c1 = loaded.sheets[0]
            .cells
            .iter()
            .find(|c| c.row == 1 && c.col == 0)
            .expect("text in date col");
        assert_eq!(c1.value, "已完成");

        // Edit date cell and preserve save -> numeric serial updated in xlsx
        if let Some(cell) = loaded.sheets[0]
            .cells
            .iter_mut()
            .find(|c| c.row == 0 && c.col == 0)
        {
            cell.value = "2026/12/20".to_string();
        }
        let mut req = save_req(&path, loaded.sheets);
        req.preserve_original = true;
        req.source_path = Some(path.to_string_lossy().into_owned());
        save_spreadsheet_inner(req).expect("preserve save date");
        let reopened =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("reopen date");
        let c0_after = reopened.sheets[0]
            .cells
            .iter()
            .find(|c| c.row == 0 && c.col == 0)
            .expect("reopened date");
        assert_eq!(c0_after.value, "2026/12/20");

        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn xlsx_borders_wrap_v_align_and_row_heights_roundtrip() {
        let tmp_dir = unique_test_dir("excel_borders");
        let path = tmp_dir.join("styled.xlsx");
        let thin_black = CellBorderSide {
            style: "thin".to_string(),
            color: Some("#000000".to_string()),
        };
        let thick_blue = CellBorderSide {
            style: "thick".to_string(),
            color: Some("#1D4ED8".to_string()),
        };
        let mut sheet = sheet_with(vec![
            CellEntry {
                row: 0,
                col: 0,
                value: "合并标题".to_string(),
                formula: None,
                style: Some(CellStyle {
                    bold: true,
                    align: Some("center".to_string()),
                    v_align: Some("middle".to_string()),
                    wrap_text: true,
                    borders: Some(CellBorders {
                        top: Some(thick_blue.clone()),
                        right: Some(thick_blue.clone()),
                        bottom: Some(thin_black.clone()),
                        left: Some(thick_blue.clone()),
                    }),
                    ..Default::default()
                }),
                num_fmt: None,
            },
            CellEntry {
                row: 1,
                col: 0,
                value: "第一行\n第二行长文本".to_string(),
                formula: None,
                style: Some(CellStyle {
                    v_align: Some("top".to_string()),
                    wrap_text: true,
                    borders: Some(CellBorders {
                        top: Some(thin_black.clone()),
                        right: Some(thin_black.clone()),
                        bottom: Some(thin_black.clone()),
                        left: Some(thin_black.clone()),
                    }),
                    ..Default::default()
                }),
                num_fmt: None,
            },
        ]);
        sheet.merges.push(MergeRange {
            start_row: 0,
            start_col: 0,
            end_row: 0,
            end_col: 2,
        });
        sheet.row_heights = vec![44.0, 64.0];

        save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("save styled");
        let mut loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open styled");

        let sh = &loaded.sheets[0];
        assert!(sh.row_heights.len() >= 2);
        assert!((sh.row_heights[0] - 44.0).abs() <= 2.0, "got {:?}", sh.row_heights);
        assert!((sh.row_heights[1] - 64.0).abs() <= 2.0, "got {:?}", sh.row_heights);

        let a1 = sh.cells.iter().find(|c| c.row == 0 && c.col == 0).expect("A1");
        let a1_st = a1.style.as_ref().expect("A1 style");
        assert!(a1_st.wrap_text);
        assert_eq!(a1_st.v_align.as_deref(), Some("middle"));
        let a1_b = a1_st.borders.as_ref().expect("A1 borders");
        assert_eq!(a1_b.top.as_ref().map(|s| s.style.as_str()), Some("thick"));
        assert_eq!(a1_b.right.as_ref().map(|s| s.style.as_str()), Some("thick"));
        assert_eq!(a1_b.bottom.as_ref().map(|s| s.style.as_str()), Some("thin"));
        assert_eq!(a1_b.left.as_ref().map(|s| s.style.as_str()), Some("thick"));

        let a2 = sh.cells.iter().find(|c| c.row == 1 && c.col == 0).expect("A2");
        let a2_st = a2.style.as_ref().expect("A2 style");
        assert!(a2_st.wrap_text);
        assert_eq!(a2_st.v_align.as_deref(), Some("top"));

        // Clear all borders in preserve mode -> must actually remove borders.
        for cell in &mut loaded.sheets[0].cells {
            if let Some(st) = &mut cell.style {
                st.borders = None;
            }
        }
        let mut req = save_req(&path, loaded.sheets);
        req.preserve_original = true;
        req.source_path = Some(path.to_string_lossy().into_owned());
        save_spreadsheet_inner(req).expect("clear borders save");

        let reopened =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("reopen cleared");
        let a1_cleared = reopened.sheets[0]
            .cells
            .iter()
            .find(|c| c.row == 0 && c.col == 0)
            .expect("A1 cleared");
        assert!(
            a1_cleared
                .style
                .as_ref()
                .and_then(|s| s.borders.as_ref())
                .is_none_or(|b| b.is_empty()),
            "borders should be cleared on preserve save"
        );
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn real_sample_sheet_if_present_formats_dates_and_borders() {
        let sample = Path::new(r"C:\Users\Alex\Downloads\信息部考核表-陈世豪-12月.xlsx");
        if !sample.exists() {
            return;
        }
        let loaded =
            open_spreadsheet_inner(sample.to_string_lossy().into_owned()).expect("open sample");
        let sh = &loaded.sheets[0];
        let get = |r: usize, c: usize| sh.cells.iter().find(|x| x.row == r && x.col == c);
        assert_eq!(get(2, 3).map(|c| c.value.as_str()), Some("2026/12/5"));
        assert_eq!(get(8, 3).map(|c| c.value.as_str()), Some("2026/12/31"));
        let a3 = get(2, 0).expect("A3");
        let a3_st = a3.style.as_ref().expect("A3 style");
        assert!(a3_st.wrap_text, "A3 should wrap_text");
        let a3_b = a3_st.borders.as_ref().expect("A3 borders");
        assert!(a3_b.top.is_some() && a3_b.left.is_some() && a3_b.right.is_some());
        let a14 = get(13, 0).expect("A14");
        let a14_b = a14
            .style
            .as_ref()
            .and_then(|s| s.borders.as_ref())
            .expect("A14 synthesized merge borders");
        assert!(
            a14_b.top.is_some()
                && a14_b.bottom.is_some()
                && a14_b.left.is_some()
                && a14_b.right.is_some()
        );
        let c3 = get(2, 2).expect("C3");
        assert!(c3.style.as_ref().is_some_and(|s| s.wrap_text));
        assert!(!sh.row_heights.is_empty());
        assert_eq!(loaded.default_font_family.as_deref(), Some("等线"));
        assert_eq!(loaded.default_font_size, Some(12.0));
        assert_eq!(loaded.col_width_mdw, Some(8.0));
        assert_eq!(a3_st.font_family.as_deref(), Some("宋体"));
        assert_eq!(a3_st.font_size, None); // A3 为 12pt，与工作簿默认字号 12pt 一致
        let a1_st = get(0, 0).and_then(|c| c.style.as_ref()).expect("A1 style");
        assert_eq!(a1_st.font_family.as_deref(), Some("宋体"));
        assert_eq!(a1_st.font_size, Some(16.0));
        let a2_st = get(1, 0).and_then(|c| c.style.as_ref()).expect("A2 style");
        assert_eq!(a2_st.font_size, Some(14.0));
        if let Some(pa) = sh.print_area.as_ref() {
            assert_eq!((pa.start_row, pa.start_col, pa.end_row, pa.end_col), (0, 0, 18, 6));
        }
        let ps = sh.page_setup.as_ref().expect("sample sheet should have page_setup");
        assert_eq!(ps.paper_size.as_deref(), Some("A4"));
        assert_eq!(ps.orientation.as_deref(), Some("landscape"));
        assert_eq!(ps.scale, Some(70));
        assert!(!ps.fit_to_page);
        assert!((ps.margin_left_mm.unwrap_or(0.0) - 17.8).abs() <= 0.2);
        assert!((ps.margin_top_mm.unwrap_or(0.0) - 19.1).abs() <= 0.2);
    }

    #[test]
    fn xlsx_font_family_size_mdw_print_options_and_titles_roundtrip() {
        let tmp_dir = unique_test_dir("font_mdw_opts");
        let path = tmp_dir.join("deep.xlsx");
        let mut book = umya_spreadsheet::new_file();
        {
            let ws = book.get_sheet_mut(&0).expect("sheet1");
            ws.set_name("考核表");
            {
                let c = ws.get_cell_mut((1, 1));
                c.set_value("标题");
                let f = c.get_style_mut().get_font_mut();
                f.set_name("宋体").set_size(11.0).set_bold(true);
            }
            ws.get_column_dimension_by_number_mut(&1).set_width(20.0);
            ws.get_print_options_mut()
                .set_horizontal_centered(true)
                .set_vertical_centered(true);
            let _ = ws.add_defined_name("_xlnm.Print_Titles", "'考核表'!$1:$2");
            if let Some(dn) = ws.get_defined_names_mut().last_mut() {
                dn.set_local_sheet_id(0);
            }
        }
        writer::xlsx::write(&book, &path).expect("write deep.xlsx");

        // Replace first <font> in styles.xml with 等线 12pt so CJK MDW=8.0 triggers,
        // and inject <printOptions gridLines="1" headings="1"/> attributes.
        let orig_bytes = fs::read(&path).expect("read deep.xlsx");
        let mut zin = ZipArchive::new(std::io::Cursor::new(orig_bytes)).expect("open zip");
        let mut entries: Vec<(String, Vec<u8>)> = Vec::new();
        for i in 0..zin.len() {
            let mut f = zin.by_index(i).expect("entry");
            let name = f.name().to_string();
            let mut buf = Vec::new();
            f.read_to_end(&mut buf).expect("read entry");
            if name == "xl/styles.xml" {
                let s = String::from_utf8(buf).expect("styles utf8");
                let patched = if let Some(idx) = s.find("<font>") {
                    if let Some(end) = s[idx..].find("</font>") {
                        let mut out = String::new();
                        out.push_str(&s[..idx]);
                        out.push_str("<font><sz val=\"12\"/><name val=\"等线\"/></font>");
                        out.push_str(&s[idx + end + 7..]);
                        out
                    } else {
                        s
                    }
                } else {
                    s
                };
                buf = patched.into_bytes();
            } else if name == "xl/worksheets/sheet1.xml" {
                let s = String::from_utf8(buf).expect("sheet1 utf8");
                let patched = s.replacen(
                    "<printOptions ",
                    "<printOptions gridLines=\"1\" headings=\"1\" ",
                    1,
                );
                buf = patched.into_bytes();
            }
            entries.push((name, buf));
        }
        drop(zin);
        {
            let out_file = File::create(&path).expect("recreate deep.xlsx");
            let mut zout = zip::ZipWriter::new(out_file);
            let opts = zip::write::SimpleFileOptions::default();
            for (name, data) in entries {
                zout.start_file(name, opts).expect("start zip file");
                zout.write_all(&data).expect("write zip entry");
            }
            zout.finish().expect("finish zip");
        }

        let mut loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open deep");
        assert_eq!(loaded.default_font_family.as_deref(), Some("等线"));
        assert_eq!(loaded.default_font_size, Some(12.0));
        assert_eq!(loaded.col_width_mdw, Some(8.0));
        // Col 1 width 20 * 8.0 + 5 = 165px
        assert!((loaded.sheets[0].col_widths[0] - 165.0).abs() <= 1.0, "got {}", loaded.sheets[0].col_widths[0]);

        let a1 = loaded.sheets[0].cells.iter().find(|c| c.row == 0 && c.col == 0).expect("A1");
        let a1_st = a1.style.as_ref().expect("A1 style");
        assert_eq!(a1_st.font_family.as_deref(), Some("宋体"));
        assert_eq!(a1_st.font_size, Some(11.0));

        let ps = loaded.sheets[0].page_setup.as_ref().expect("page_setup");
        assert!(ps.horizontal_centered);
        assert!(ps.vertical_centered);
        assert_eq!(ps.grid_lines, Some(true));
        assert_eq!(ps.headings, Some(true));
        assert_eq!(ps.print_title_rows, Some((0, 1)));

        // Preserve save keeps MDW 8.0 column width without drift and updates cell font_family.
        loaded.sheets[0].cells[0].style.as_mut().unwrap().font_family = Some("楷体".to_string());
        let mut req = save_req(&path, loaded.sheets);
        req.preserve_original = true;
        req.source_path = Some(path.to_string_lossy().into_owned());
        req.col_width_mdw = loaded.col_width_mdw;
        save_spreadsheet_inner(req).expect("preserve save");

        let reopened =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("reopen");
        assert!((reopened.sheets[0].col_widths[0] - 165.0).abs() <= 1.0);
        let a1_re = reopened.sheets[0].cells.iter().find(|c| c.row == 0 && c.col == 0).expect("A1 re");
        assert_eq!(
            a1_re.style.as_ref().and_then(|s| s.font_family.as_deref()),
            Some("楷体")
        );
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn xlsx_reads_page_setup_orientation_scale_fit_and_margins() {
        let tmp_dir = unique_test_dir("page_setup");
        let path = tmp_dir.join("ps.xlsx");
        let mut book = umya_spreadsheet::new_file();
        {
            let ws1 = book.get_sheet_mut(&0).expect("sheet1");
            ws1.set_name("百分比缩放");
            ws1.get_cell_mut((1, 1)).set_value("标题");
            ws1.get_page_setup_mut()
                .set_paper_size(9)
                .set_orientation(OrientationValues::Landscape)
                .set_scale(70);
            ws1.get_page_margins_mut()
                .set_left(0.7)
                .set_right(0.7)
                .set_top(0.75)
                .set_bottom(0.75);
        }
        {
            let ws2 = book.new_sheet("缩为一页").expect("sheet2");
            ws2.get_cell_mut((1, 1)).set_value("正文");
            ws2.get_page_setup_mut()
                .set_paper_size(1)
                .set_orientation(OrientationValues::Portrait)
                .set_fit_to_width(1)
                .set_fit_to_height(1);
        }
        writer::xlsx::write(&book, &path).expect("write initial ps.xlsx");

        // Inject <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr> onto sheet2 XML.
        let orig_bytes = fs::read(&path).expect("read written ps.xlsx");
        let mut zin = ZipArchive::new(std::io::Cursor::new(orig_bytes)).expect("open zip");
        let mut entries: Vec<(String, Vec<u8>)> = Vec::new();
        for i in 0..zin.len() {
            let mut f = zin.by_index(i).expect("entry");
            let name = f.name().to_string();
            let mut buf = Vec::new();
            f.read_to_end(&mut buf).expect("read entry");
            if name == "xl/worksheets/sheet2.xml" {
                let s = String::from_utf8(buf).expect("utf8 sheet2");
                let patched = if s.contains("<sheetPr") {
                    s.replacen("<sheetPr>", "<sheetPr><pageSetUpPr fitToPage=\"1\"/>", 1)
                } else {
                    s.replacen(
                        "<dimension",
                        "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr><dimension",
                        1,
                    )
                };
                buf = patched.into_bytes();
            }
            entries.push((name, buf));
        }
        drop(zin);
        {
            let out_file = File::create(&path).expect("recreate ps.xlsx");
            let mut zout = zip::ZipWriter::new(out_file);
            let opts = zip::write::SimpleFileOptions::default();
            for (name, data) in entries {
                zout.start_file(name, opts).expect("start zip file");
                zout.write_all(&data).expect("write zip entry");
            }
            zout.finish().expect("finish zip");
        }

        let loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open ps.xlsx");
        let ps1 = loaded.sheets[0].page_setup.as_ref().expect("sheet1 page_setup");
        assert_eq!(ps1.paper_size.as_deref(), Some("A4"));
        assert_eq!(ps1.orientation.as_deref(), Some("landscape"));
        assert_eq!(ps1.scale, Some(70));
        assert!(!ps1.fit_to_page);
        assert!((ps1.margin_left_mm.unwrap_or(0.0) - 17.8).abs() <= 0.2);
        assert!((ps1.margin_top_mm.unwrap_or(0.0) - 19.1).abs() <= 0.2);

        let ps2 = loaded.sheets[1].page_setup.as_ref().expect("sheet2 page_setup");
        assert_eq!(ps2.paper_size.as_deref(), Some("Letter"));
        assert_eq!(ps2.orientation.as_deref(), Some("portrait"));
        assert!(ps2.fit_to_page);
        assert_eq!(ps2.fit_to_width, Some(1));
        assert_eq!(ps2.fit_to_height, Some(1));

        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn xlsx_print_area_roundtrip_and_clear() {
        let tmp_dir = unique_test_dir("print_area");
        let path = tmp_dir.join("pa.xlsx");
        let mut sheet = sheet_with(vec![
            CellEntry {
                row: 1,
                col: 1,
                value: "区域起点".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            },
            CellEntry {
                row: 20,
                col: 0,
                value: "区域外备注".to_string(),
                formula: None,
                style: None,
                num_fmt: None,
            },
        ]);
        sheet.print_area = Some(MergeRange {
            start_row: 1,
            start_col: 1,
            end_row: 18,
            end_col: 6,
        });

        save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("save print_area");
        let mut loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open print_area");
        let pa = loaded.sheets[0].print_area.as_ref().expect("loaded print_area");
        assert_eq!((pa.start_row, pa.start_col, pa.end_row, pa.end_col), (1, 1, 18, 6));

        loaded.sheets[0].print_area = None;
        let mut req = save_req(&path, loaded.sheets);
        req.preserve_original = true;
        req.source_path = Some(path.to_string_lossy().into_owned());
        save_spreadsheet_inner(req).expect("clear print_area save");

        let reopened =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("reopen cleared pa");
        assert!(reopened.sheets[0].print_area.is_none());
        let _ = fs::remove_dir_all(&tmp_dir);
    }

    #[test]
    fn xlsx_reset_row_height_in_preserve_mode_clears_custom_height() {
        let tmp_dir = unique_test_dir("row_ht_reset");
        let path = tmp_dir.join("row_reset.xlsx");
        let mut sheet = sheet_with(vec![CellEntry {
            row: 0,
            col: 0,
            value: "自定义行高".to_string(),
            formula: None,
            style: None,
            num_fmt: None,
        }]);
        sheet.row_heights = vec![64.0];
        save_spreadsheet_inner(save_req(&path, vec![sheet])).expect("seed save");

        let mut loaded =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("open seeded");
        assert!(
            loaded.sheets[0].row_heights.first().copied().unwrap_or(0.0) >= 60.0,
            "expected custom row height, got {:?}",
            loaded.sheets[0].row_heights
        );

        loaded.sheets[0].row_heights[0] = 0.0;
        let mut req = save_req(&path, loaded.sheets);
        req.preserve_original = true;
        req.source_path = Some(path.to_string_lossy().into_owned());
        save_spreadsheet_inner(req).expect("preserve reset height");

        let reopened =
            open_spreadsheet_inner(path.to_string_lossy().into_owned()).expect("reopen reset");
        assert!(
            reopened.sheets[0]
                .row_heights
                .first()
                .copied()
                .unwrap_or(0.0)
                <= 0.0,
            "custom row height should be cleared, got {:?}",
            reopened.sheets[0].row_heights
        );
        let _ = fs::remove_dir_all(&tmp_dir);
    }
}
