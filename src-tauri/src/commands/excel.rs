use crate::commands::common::{
    atomic_replace, check_existing_file, check_not_externally_modified, escape_csv_cell,
    extension_of, file_modified_ms, looks_like_formula_text, read_limited, run_blocking,
    sanitize_xml_text, validate_path_with_ext, validate_zip_package, TempFileGuard,
    MAX_CELL_TEXT_CHARS, MAX_CELLS_TOTAL, MAX_CSV_BYTES, MAX_FILE_BYTES, MAX_MERGES_PER_SHEET,
    MAX_SHEETS, MAX_XML_BYTES,
};
use crate::models::{
    CellEntry, CellStyle, MergeRange, SaveResult, SaveSpreadsheetRequest, SheetData,
    SpreadsheetData,
};
use calamine::{open_workbook_auto, Data, Reader};
use encoding_rs::GB18030;
use quick_xml::events::Event as XmlEvent;
use quick_xml::reader::Reader as XmlReader;
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{BufReader, Read, Seek, SeekFrom, Write};
use std::path::Path;
use umya_spreadsheet::structs::{HorizontalAlignmentValues, Style};
use umya_spreadsheet::{reader, writer, Spreadsheet};
use zip::ZipArchive;

const MAX_EDIT_ROWS: usize = 5000;
const MAX_EDIT_COLS: usize = 200;
const MAX_CSV_SCAN_ROWS: usize = 200_000;
const COL_WIDTH_PX_PER_UNIT: f64 = 7.5;
const MIN_COL_WIDTH_PX: f64 = 24.0;
const MAX_COL_WIDTH_PX: f64 = 1200.0;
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
        cells: Vec::new(),
        merges: Vec::new(),
        total_rows: 0,
        truncated: false,
        total_cols: 0,
        truncated_cols: false,
        cells_incomplete: false,
        merges_incomplete: false,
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

fn width_units_to_px(width_units: f64) -> Option<f64> {
    if !width_units.is_finite() || width_units <= 0.0 {
        return None;
    }
    Some((width_units * COL_WIDTH_PX_PER_UNIT).clamp(MIN_COL_WIDTH_PX, MAX_COL_WIDTH_PX))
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
        let default_width_px = width_units_to_px(*ws.get_sheet_format_properties().get_default_column_width())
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
                if let Some(px) = width_units_to_px(w_units) {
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
                    if let Some(px) = width_units_to_px(w_units) {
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

        let display_rows = max_row.max(30);
        let display_cols = max_col.max(12);

        let mut col_widths = Vec::with_capacity(display_cols);
        for c in 1..=display_cols {
            let width_px = width_map
                .get(&(c as u32))
                .and_then(|&w| width_units_to_px(w))
                .unwrap_or(default_width_px);
            col_widths.push(width_px.round());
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

            let display_val = if formula.is_some() && raw_value.is_empty() {
                cell.get_cell_value().get_value().to_string()
            } else {
                raw_value
            };
            let display_val: String = display_val.chars().take(MAX_CELL_TEXT_CHARS).collect();

            let mut style = CellStyle::default();
            let st = cell.get_style();
            if let Some(font) = st.get_font() {
                if *font.get_bold() {
                    style.bold = true;
                }
                if *font.get_italic() {
                    style.italic = true;
                }
                let fsz = *font.get_size();
                if fsz.is_finite() && fsz > 0.0 && (fsz - 11.0).abs() > 0.5 {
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
            }
            if let Some(bg) = st.get_background_color() {
                if let Some(hex) = normalize_hex_color(bg.get_argb()) {
                    if hex != "#FFFFFF" && hex != "#000000" {
                        style.bg_color = Some(hex);
                    }
                }
            }

            let style_opt = if style.is_default() { None } else { Some(style) };

            if !display_val.is_empty() || formula.is_some() || style_opt.is_some() {
                total_cells += 1;
                cells.push(CellEntry {
                    row,
                    col,
                    value: display_val,
                    formula,
                    style: style_opt,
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

        sheets.push(SheetData {
            name,
            rows: display_rows,
            cols: display_cols,
            col_widths,
            cells,
            merges,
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
        Data::DateTime(dt) => dt.to_string(),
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
            cells,
            merges: Vec::new(),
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
            cells: parsed.cells,
            merges: Vec::new(),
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
    if let Some(ref bg) = style.bg_color {
        st.set_background_color(to_argb(bg));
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

    let mut book = if req.preserve_original {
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
        reader::xlsx::read(&src).map_err(|e| {
            format!("读取源 .xlsx 失败，已中止保存（未改动原文件）: {}", e)
        })?
    } else {
        umya_spreadsheet::new_file_empty_worksheet()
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

        let orig_default_px =
            width_units_to_px(*ws.get_sheet_format_properties().get_default_column_width())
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
                let excel_w = ((*w_px / COL_WIDTH_PX_PER_UNIT)
                    .clamp(
                        MIN_COL_WIDTH_PX / COL_WIDTH_PX_PER_UNIT,
                        MAX_COL_WIDTH_PX / COL_WIDTH_PX_PER_UNIT,
                    )
                    * 100.0)
                    .round()
                    / 100.0;
                let col_dim = ws.get_column_dimension_by_number_mut(&col_num);
                col_dim.set_width(excel_w);
                col_dim.set_auto_width(false);
                col_dim.set_best_fit(false);
            }
        }

        for entry in &sheet_data.cells {
            let col_num = (entry.col + 1) as u32;
            let row_num = (entry.row + 1) as u32;
            let cell = ws.get_cell_mut((col_num, row_num));
            let (clean_value, _) = sanitize_xml_text(&entry.value);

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
                None => set_cell_text(cell, clean_value),
            }

            if let Some(ref st) = entry.style {
                apply_style_to_cell(cell, st);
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
            cells,
            merges: Vec::new(),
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
            },
            CellEntry {
                row: 1,
                col: 0,
                value: "打印机耗材".to_string(),
                formula: None,
                style: None,
            },
            CellEntry {
                row: 2,
                col: 1,
                value: "320".to_string(),
                formula: Some("=SUM(B2:B2)".to_string()),
                style: None,
            },
            // Text starting with '=' must round-trip as text, not a formula.
            CellEntry {
                row: 3,
                col: 0,
                value: "=这不是公式".to_string(),
                formula: None,
                style: None,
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
            },
            CellEntry {
                row: 1,
                col: 0,
                value: "00123".to_string(),
                formula: None,
                style: None,
            },
            CellEntry {
                row: 2,
                col: 0,
                value: "42".to_string(),
                formula: None,
                style: None,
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
            cells: vec![CellEntry {
                row: 0,
                col: 0,
                value: "标题".to_string(),
                formula: None,
                style: None,
            }],
            merges: Vec::new(),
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
            (loaded.sheets[0].col_widths[0] - 240.0).abs() <= 1.0,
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
}
