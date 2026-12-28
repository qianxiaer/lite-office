//! PowerPoint (.pptx / .ppt) read-only viewing support.
//!
//! .pptx is parsed natively: the OOXML package is validated with the same
//! caps as .docx (entry count, uncompressed sizes, traversal names), then
//! slide XML is reduced to positioned shapes (text paragraphs with run
//! styling, pictures as data URIs, tables as cell text). Layout masters,
//! themes, animations and SmartArt are intentionally not reproduced; the
//! frontend renders an approximation and says so.
//!
//! Legacy .ppt (OLE2 binary) has no safe pure-Rust parser here, so it goes
//! through the same conversion path as .doc: LibreOffice with a
//! macro-disabled profile first, then PowerPoint/WPS COM with
//! AutomationSecurity=ForceDisable on Windows. Without a converter the
//! open fails with an explicit message instead of a garbled view.
//!
//! Viewing only: no editing/saving. The UI states this up front.

use crate::commands::common::{
    check_existing_file, cleanup_stale_temp_dirs, create_private_temp_dir, extension_of,
    file_modified_ms, read_limited, run_blocking, run_with_timeout, soffice_candidates,
    validate_path_with_ext, validate_zip_package, MAX_FILE_BYTES, MAX_XML_BYTES,
};
#[cfg(target_os = "windows")]
use crate::commands::common::powershell_path;
use crate::models::{PptDocumentData, PptParagraph, PptRun, PptShape, PptSlide};
use base64::engine::general_purpose::STANDARD as BASE64;
use base64::Engine;
use quick_xml::events::{BytesStart, Event};
use quick_xml::reader::Reader;
use std::collections::HashMap;
use std::fs::{self, File};
use std::path::{Path, PathBuf};
use std::process::Command;
use std::time::Duration;
use zip::ZipArchive;

#[cfg(target_os = "windows")]
use std::os::windows::process::CommandExt;

#[cfg(target_os = "windows")]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

const CONVERT_TIMEOUT: Duration = Duration::from_secs(90);
/// Slide count cap: a deck beyond this is truncated with a warning rather
/// than pinning unbounded IPC payload per tab.
const MAX_SLIDES: usize = 500;
const MAX_SHAPES_PER_SLIDE: usize = 2000;
const MAX_PARAGRAPHS_PER_SHAPE: usize = 2000;
const MAX_RUN_CHARS: usize = 100_000;
/// Total embedded-image budget (raw bytes) across the deck. Images past
/// the budget are dropped with a warning; text keeps working.
const MAX_IMAGE_TOTAL_BYTES: u64 = 32 * 1024 * 1024;
const MAX_IMAGE_BYTES: u64 = 16 * 1024 * 1024;
/// Default 16:9 slide size (EMU) when presentation.xml omits sldSz.
const DEFAULT_SLIDE_W: i64 = 12_192_000;
const DEFAULT_SLIDE_H: i64 = 6_858_000;

fn extract_file_name(path: &Path) -> String {
    path.file_name()
        .and_then(|n| n.to_str())
        .unwrap_or("未命名演示文稿")
        .to_string()
}

fn attr(e: &BytesStart, name: &[u8]) -> Option<String> {
    for a in e.attributes().flatten() {
        if a.key.as_ref() == name || a.key.local_name().as_ref() == name {
            return Some(String::from_utf8_lossy(&a.value).into_owned());
        }
    }
    None
}

fn local_is(name: &quick_xml::name::QName, local: &[u8]) -> bool {
    name.local_name().as_ref() == local
}

/// Read one zip entry with a hard cap; None when absent.
fn read_entry(
    archive: &mut ZipArchive<File>,
    name: &str,
    limit: u64,
) -> Result<Option<Vec<u8>>, String> {
    match archive.by_name(name) {
        Ok(entry) => Ok(Some(read_limited(entry, limit, name)?)),
        Err(_) => Ok(None),
    }
}

/// Resolve a relationship target against its source part directory.
/// Rejects absolute/remote targets (external links are never followed).
fn resolve_target(source_part: &str, target: &str) -> Option<String> {
    if target.contains("://") || target.starts_with('/') {
        return None;
    }
    let mut parts: Vec<&str> = source_part.split('/').collect();
    parts.pop(); // drop file name, keep directory
    for seg in target.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop()?;
            }
            s => parts.push(s),
        }
    }
    Some(parts.join("/"))
}

/// Parse a .rels part into id -> resolved target path.
fn parse_rels(xml: &[u8], source_part: &str) -> HashMap<String, String> {
    let mut map = HashMap::new();
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(true);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if local_is(&e.name(), b"Relationship") => {
                if let (Some(id), Some(target)) = (attr(&e, b"Id"), attr(&e, b"Target")) {
                    if attr(&e, b"TargetMode").as_deref() == Some("External") {
                        continue;
                    }
                    if let Some(resolved) = resolve_target(source_part, &target) {
                        map.insert(id, resolved);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    map
}

/// Slide order + size from ppt/presentation.xml and its rels.
fn parse_presentation(
    archive: &mut ZipArchive<File>,
) -> Result<(i64, i64, Vec<String>), String> {
    let xml = read_entry(archive, "ppt/presentation.xml", MAX_XML_BYTES)?
        .ok_or_else(|| "该文件不是有效的 .pptx（缺少 ppt/presentation.xml）".to_string())?;
    let rels_xml = read_entry(archive, "ppt/_rels/presentation.xml.rels", MAX_XML_BYTES)?
        .unwrap_or_default();
    let rels = parse_rels(&rels_xml, "ppt/presentation.xml");

    let mut width = DEFAULT_SLIDE_W;
    let mut height = DEFAULT_SLIDE_H;
    let mut slide_parts: Vec<String> = Vec::new();
    let mut reader = Reader::from_reader(&xml[..]);
    reader.config_mut().trim_text(true);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                if local_is(&e.name(), b"sldSz") {
                    if let Some(cx) = attr(&e, b"cx").and_then(|v| v.parse::<i64>().ok()) {
                        if cx > 0 {
                            width = cx;
                        }
                    }
                    if let Some(cy) = attr(&e, b"cy").and_then(|v| v.parse::<i64>().ok()) {
                        if cy > 0 {
                            height = cy;
                        }
                    }
                } else if local_is(&e.name(), b"sldId") {
                    // r:id attribute (prefix varies by generator).
                    // <p:sldId id="256" r:id="rId2"/>: the plain id is
                    // numeric, the relationship id carries a prefix.
                    let rid = e
                        .attributes()
                        .flatten()
                        .filter(|a| a.key.local_name().as_ref() == b"id")
                        .find(|a| a.key.prefix().is_some())
                        .map(|a| String::from_utf8_lossy(&a.value).into_owned());
                    if let Some(part) = rid.and_then(|id| rels.get(&id).cloned()) {
                        slide_parts.push(part);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    if slide_parts.is_empty() {
        return Err("该 .pptx 没有可读取的幻灯片".to_string());
    }
    Ok((width, height, slide_parts))
}

#[derive(Default)]
struct ShapeBuilder {
    x: i64,
    y: i64,
    w: i64,
    h: i64,
    has_xfrm: bool,
    paragraphs: Vec<PptParagraph>,
    image_rid: Option<String>,
    table_rows: Vec<Vec<String>>,
    fill_color: Option<String>,
}

fn srgb_color(e: &BytesStart) -> Option<String> {
    attr(e, b"val").and_then(|v| {
        let v = v.trim();
        if v.len() == 6 && v.chars().all(|c| c.is_ascii_hexdigit()) {
            Some(format!("#{}", v.to_ascii_uppercase()))
        } else {
            None
        }
    })
}

/// Parse one slide XML into shapes. Group shapes (p:grpSp) are flattened:
/// child offsets are used as-is (group transform not applied), which keeps
/// text visible even when exact placement drifts.
fn parse_slide_xml(xml: &[u8]) -> Vec<ShapeBuilder> {
    let mut shapes: Vec<ShapeBuilder> = Vec::new();
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);

    // Stack of shape builders; text frames attach to the innermost.
    let mut stack: Vec<ShapeBuilder> = Vec::new();
    let mut in_txbody = 0usize;
    let mut cur_para: Option<PptParagraph> = None;
    let mut cur_run: Option<PptRun> = None;
    let mut in_run_text = false;
    let mut in_table = 0usize;
    let mut cur_row: Vec<String> = Vec::new();
    let mut cur_cell: Option<String> = None;
    // Fill color context: solidFill directly under spPr (not run props).
    let mut fill_depth: Option<usize> = None;
    let mut depth = 0usize;

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                depth += 1;
                let local = e.name().local_name().as_ref().to_vec();
                match local.as_slice() {
                    b"sp" | b"pic" | b"graphicFrame" | b"cxnSp" => {
                        stack.push(ShapeBuilder::default());
                    }
                    b"off" => {
                        if let Some(top) = stack.last_mut() {
                            if !top.has_xfrm {
                                top.x = attr(&e, b"x")
                                    .and_then(|v| v.parse().ok())
                                    .unwrap_or(0);
                                top.y = attr(&e, b"y")
                                    .and_then(|v| v.parse().ok())
                                    .unwrap_or(0);
                            }
                        }
                    }
                    b"ext" => {
                        if let Some(top) = stack.last_mut() {
                            if !top.has_xfrm {
                                top.w = attr(&e, b"cx")
                                    .and_then(|v| v.parse().ok())
                                    .unwrap_or(0);
                                top.h = attr(&e, b"cy")
                                    .and_then(|v| v.parse().ok())
                                    .unwrap_or(0);
                                top.has_xfrm = true;
                            }
                        }
                    }
                    b"blip" => {
                        let rid = e
                            .attributes()
                            .flatten()
                            .find(|a| a.key.local_name().as_ref() == b"embed")
                            .map(|a| String::from_utf8_lossy(&a.value).into_owned());
                        if let (Some(top), Some(rid)) = (stack.last_mut(), rid) {
                            top.image_rid = Some(rid);
                        }
                    }
                    b"solidFill" => {
                        if in_txbody == 0 {
                            fill_depth = Some(depth);
                        }
                    }
                    b"srgbClr" => {
                        if let Some(run) = cur_run.as_mut() {
                            if run.color.is_none() {
                                run.color = srgb_color(&e);
                            }
                        } else if fill_depth.is_some() {
                            if let Some(top) = stack.last_mut() {
                                if top.fill_color.is_none() {
                                    top.fill_color = srgb_color(&e);
                                }
                            }
                        }
                    }
                    b"txBody" => in_txbody += 1,
                    b"tbl" => in_table += 1,
                    b"tr" if in_table > 0 => cur_row = Vec::new(),
                    b"tc" if in_table > 0 => cur_cell = Some(String::new()),
                    b"p" if in_txbody > 0 => {
                        cur_para = Some(PptParagraph {
                            runs: Vec::new(),
                            align: None,
                            level: 0,
                        });
                    }
                    b"pPr" if in_txbody > 0 => {
                        if let Some(para) = cur_para.as_mut() {
                            para.level = attr(&e, b"lvl")
                                .and_then(|v| v.parse().ok())
                                .unwrap_or(0);
                            para.align = attr(&e, b"algn").map(|a| match a.as_str() {
                                "ctr" => "center".to_string(),
                                "r" => "right".to_string(),
                                "just" => "justify".to_string(),
                                _ => "left".to_string(),
                            });
                        }
                    }
                    b"r" if in_txbody > 0 => {
                        cur_run = Some(PptRun {
                            text: String::new(),
                            bold: false,
                            italic: false,
                            font_size: None,
                            color: None,
                        });
                    }
                    b"rPr" if in_txbody > 0 => {
                        if let Some(run) = cur_run.as_mut() {
                            run.bold = attr(&e, b"b").as_deref() == Some("1");
                            run.italic = attr(&e, b"i").as_deref() == Some("1");
                            // sz is in hundredths of a point.
                            run.font_size = attr(&e, b"sz")
                                .and_then(|v| v.parse::<f64>().ok())
                                .map(|v| v / 100.0)
                                .filter(|v| *v > 0.0 && *v <= 400.0);
                        }
                    }
                    b"t" if in_txbody > 0 => in_run_text = true,
                    b"br" if in_txbody > 0 => {
                        if let Some(run) = cur_run.as_mut() {
                            run.text.push('\n');
                        } else if let Some(para) = cur_para.as_mut() {
                            para.runs.push(PptRun {
                                text: "\n".to_string(),
                                bold: false,
                                italic: false,
                                font_size: None,
                                color: None,
                            });
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                // Self-closing variants of the leaf elements we care about.
                let local = e.name().local_name().as_ref().to_vec();
                match local.as_slice() {
                    b"off" | b"ext" | b"blip" | b"srgbClr" | b"rPr" | b"pPr" => {
                        // Re-dispatch through the Start arm by simulating:
                        // quick-xml gives Empty separately, so handle inline.
                        match local.as_slice() {
                            b"off" => {
                                if let Some(top) = stack.last_mut() {
                                    if !top.has_xfrm {
                                        top.x = attr(&e, b"x")
                                            .and_then(|v| v.parse().ok())
                                            .unwrap_or(0);
                                        top.y = attr(&e, b"y")
                                            .and_then(|v| v.parse().ok())
                                            .unwrap_or(0);
                                    }
                                }
                            }
                            b"ext" => {
                                if let Some(top) = stack.last_mut() {
                                    if !top.has_xfrm {
                                        top.w = attr(&e, b"cx")
                                            .and_then(|v| v.parse().ok())
                                            .unwrap_or(0);
                                        top.h = attr(&e, b"cy")
                                            .and_then(|v| v.parse().ok())
                                            .unwrap_or(0);
                                        top.has_xfrm = true;
                                    }
                                }
                            }
                            b"blip" => {
                                let rid = e
                                    .attributes()
                                    .flatten()
                                    .find(|a| a.key.local_name().as_ref() == b"embed")
                                    .map(|a| String::from_utf8_lossy(&a.value).into_owned());
                                if let (Some(top), Some(rid)) = (stack.last_mut(), rid) {
                                    top.image_rid = Some(rid);
                                }
                            }
                            b"srgbClr" => {
                                if let Some(run) = cur_run.as_mut() {
                                    if run.color.is_none() {
                                        run.color = srgb_color(&e);
                                    }
                                } else if fill_depth.is_some() {
                                    if let Some(top) = stack.last_mut() {
                                        if top.fill_color.is_none() {
                                            top.fill_color = srgb_color(&e);
                                        }
                                    }
                                }
                            }
                            b"rPr" => {
                                if let Some(run) = cur_run.as_mut() {
                                    run.bold = attr(&e, b"b").as_deref() == Some("1");
                                    run.italic = attr(&e, b"i").as_deref() == Some("1");
                                    run.font_size = attr(&e, b"sz")
                                        .and_then(|v| v.parse::<f64>().ok())
                                        .map(|v| v / 100.0)
                                        .filter(|v| *v > 0.0 && *v <= 400.0);
                                }
                            }
                            b"pPr" => {
                                if let Some(para) = cur_para.as_mut() {
                                    para.level = attr(&e, b"lvl")
                                        .and_then(|v| v.parse().ok())
                                        .unwrap_or(0);
                                    para.align = attr(&e, b"algn").map(|a| match a.as_str() {
                                        "ctr" => "center".to_string(),
                                        "r" => "right".to_string(),
                                        "just" => "justify".to_string(),
                                        _ => "left".to_string(),
                                    });
                                }
                            }
                            _ => {}
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(t)) => {
                if in_run_text {
                    if let Ok(text) = t.unescape() {
                        if let Some(cell) = cur_cell.as_mut() {
                            if cell.len() < MAX_RUN_CHARS {
                                cell.push_str(&text);
                            }
                        } else if let Some(run) = cur_run.as_mut() {
                            if run.text.len() < MAX_RUN_CHARS {
                                run.text.push_str(&text);
                            }
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                let local = e.name().local_name().as_ref().to_vec();
                match local.as_slice() {
                    b"sp" | b"pic" | b"graphicFrame" | b"cxnSp" => {
                        if let Some(done) = stack.pop() {
                            if shapes.len() < MAX_SHAPES_PER_SLIDE {
                                shapes.push(done);
                            }
                        }
                    }
                    b"solidFill" => {
                        if fill_depth == Some(depth) {
                            fill_depth = None;
                        }
                    }
                    b"txBody" => in_txbody = in_txbody.saturating_sub(1),
                    b"tbl" => in_table = in_table.saturating_sub(1),
                    b"tr" if in_table > 0 => {
                        if let Some(top) = stack.last_mut() {
                            top.table_rows.push(std::mem::take(&mut cur_row));
                        }
                    }
                    b"tc" if in_table > 0 => {
                        if let Some(cell) = cur_cell.take() {
                            cur_row.push(cell.trim().to_string());
                        }
                    }
                    b"t" => in_run_text = false,
                    b"r" if in_txbody > 0 => {
                        if let (Some(run), Some(para)) = (cur_run.take(), cur_para.as_mut()) {
                            if !run.text.is_empty() {
                                para.runs.push(run);
                            }
                        }
                    }
                    b"p" if in_txbody > 0 => {
                        if let Some(para) = cur_para.take() {
                            if in_table == 0 {
                                if let Some(top) = stack.last_mut() {
                                    if top.paragraphs.len() < MAX_PARAGRAPHS_PER_SHAPE {
                                        top.paragraphs.push(para);
                                    }
                                }
                            }
                        }
                    }
                    _ => {}
                }
                depth = depth.saturating_sub(1);
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    shapes
}

/// Speaker-notes plain text from a notesSlide part.
fn parse_notes_text(xml: &[u8]) -> Option<String> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut lines: Vec<String> = Vec::new();
    let mut cur = String::new();
    let mut in_text = false;
    let mut in_para = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                if local_is(&e.name(), b"p") {
                    in_para = true;
                    cur.clear();
                } else if local_is(&e.name(), b"t") {
                    in_text = true;
                }
            }
            Ok(Event::Text(t)) => {
                if in_text && in_para {
                    if let Ok(text) = t.unescape() {
                        cur.push_str(&text);
                    }
                }
            }
            Ok(Event::End(e)) => {
                if local_is(&e.name(), b"t") {
                    in_text = false;
                } else if local_is(&e.name(), b"p") {
                    in_para = false;
                    let line = cur.trim().to_string();
                    // Skip the slide-number placeholder line.
                    if !line.is_empty()
                        && line.parse::<u32>().is_err()
                        && !line.starts_with('<')
                    {
                        lines.push(line);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    if lines.is_empty() {
        None
    } else {
        Some(lines.join("\n"))
    }
}

fn image_mime(part: &str) -> Option<&'static str> {
    let lower = part.to_ascii_lowercase();
    if lower.ends_with(".png") {
        Some("image/png")
    } else if lower.ends_with(".jpg") || lower.ends_with(".jpeg") {
        Some("image/jpeg")
    } else if lower.ends_with(".gif") {
        Some("image/gif")
    } else if lower.ends_with(".bmp") {
        Some("image/bmp")
    } else if lower.ends_with(".webp") {
        Some("image/webp")
    } else {
        // emf/wmf/svg/tiff etc. are not rendered by the webview reliably.
        None
    }
}

fn load_pptx(
    pptx_path: &Path,
    display_path: &Path,
    source_format: &str,
    mode: &str,
    notice: Option<String>,
    extra_warnings: Vec<String>,
) -> Result<PptDocumentData, String> {
    check_existing_file(pptx_path, MAX_FILE_BYTES)?;
    let entries = validate_zip_package(pptx_path)?;
    let names: Vec<String> = entries.iter().map(|e| e.name.clone()).collect();
    if !names.iter().any(|n| n == "[Content_Types].xml")
        || !names.iter().any(|n| n == "ppt/presentation.xml")
    {
        return Err("该文件不是有效的 .pptx 演示文稿（缺少必需部件）".to_string());
    }

    let file = File::open(pptx_path).map_err(|e| format!("打开 .pptx 文件失败: {}", e))?;
    let mut archive =
        ZipArchive::new(file).map_err(|e| format!("无效的 .pptx 压缩包结构: {}", e))?;

    let (slide_w, slide_h, slide_parts) = parse_presentation(&mut archive)?;

    let mut warnings = extra_warnings;
    if names
        .iter()
        .any(|n| n.to_ascii_lowercase().contains("vbaproject"))
    {
        warnings.push("该演示文稿包含宏（VBA）。LiteOffice 不会执行宏。".to_string());
    }
    if names
        .iter()
        .any(|n| n.starts_with("ppt/embeddings/") || n.starts_with("ppt/activeX/"))
    {
        warnings.push("该演示文稿包含嵌入对象/ActiveX 控件，LiteOffice 不会运行它们。".to_string());
    }

    let total_slides = slide_parts.len();
    let mut slides: Vec<PptSlide> = Vec::new();
    let mut image_budget = MAX_IMAGE_TOTAL_BYTES;
    let mut skipped_images = 0usize;

    for part in slide_parts.iter().take(MAX_SLIDES) {
        let Some(xml) = read_entry(&mut archive, part, MAX_XML_BYTES)? else {
            warnings.push(format!("幻灯片部件 {} 缺失，已跳过。", part));
            continue;
        };
        // Slide rels live next to the part: ppt/slides/_rels/slide1.xml.rels
        let (dir, file_name) = match part.rsplit_once('/') {
            Some((d, f)) => (d.to_string(), f.to_string()),
            None => (String::new(), part.clone()),
        };
        let rels_name = format!("{}/_rels/{}.rels", dir, file_name);
        let rels = match read_entry(&mut archive, &rels_name, MAX_XML_BYTES)? {
            Some(bytes) => parse_rels(&bytes, part),
            None => HashMap::new(),
        };

        let builders = parse_slide_xml(&xml);
        let mut shapes: Vec<PptShape> = Vec::new();
        for b in builders {
            let has_text = b
                .paragraphs
                .iter()
                .any(|p| p.runs.iter().any(|r| !r.text.trim().is_empty()));
            let is_table = !b.table_rows.is_empty();
            let mut image_data_uri: Option<String> = None;
            if let Some(rid) = &b.image_rid {
                if let Some(target) = rels.get(rid) {
                    match image_mime(target) {
                        Some(mime) => {
                            match read_entry(&mut archive, target, MAX_IMAGE_BYTES) {
                                Ok(Some(bytes)) => {
                                    let len = bytes.len() as u64;
                                    if len <= image_budget {
                                        image_budget -= len;
                                        image_data_uri = Some(format!(
                                            "data:{};base64,{}",
                                            mime,
                                            BASE64.encode(&bytes)
                                        ));
                                    } else {
                                        skipped_images += 1;
                                    }
                                }
                                _ => skipped_images += 1,
                            }
                        }
                        None => skipped_images += 1,
                    }
                }
            }
            if !has_text && !is_table && image_data_uri.is_none() && b.fill_color.is_none() {
                continue; // empty placeholder / decorative shape without fill
            }
            let kind = if is_table {
                "table"
            } else if image_data_uri.is_some() && !has_text {
                "image"
            } else {
                "text"
            };
            // Fractions of slide size; shapes without a transform get a
            // full-width flow box so their text is still visible.
            let (x, y, w, h) = if b.has_xfrm && b.w > 0 && b.h > 0 {
                (
                    b.x as f64 / slide_w as f64,
                    b.y as f64 / slide_h as f64,
                    b.w as f64 / slide_w as f64,
                    b.h as f64 / slide_h as f64,
                )
            } else {
                (0.05, 0.05, 0.9, 0.9)
            };
            shapes.push(PptShape {
                kind: kind.to_string(),
                x,
                y,
                w,
                h,
                paragraphs: b.paragraphs,
                image_data_uri,
                table_rows: b.table_rows,
                fill_color: b.fill_color,
            });
        }

        // Speaker notes via the slide's notesSlide relationship.
        let mut notes = None;
        for target in rels.values() {
            if target.contains("notesSlides/") {
                if let Ok(Some(bytes)) = read_entry(&mut archive, target, MAX_XML_BYTES) {
                    notes = parse_notes_text(&bytes);
                }
                break;
            }
        }

        slides.push(PptSlide { shapes, notes });
    }

    if total_slides > MAX_SLIDES {
        warnings.push(format!(
            "该演示文稿共 {} 页，仅加载前 {} 页。",
            total_slides, MAX_SLIDES
        ));
    }
    if skipped_images > 0 {
        warnings.push(format!(
            "有 {} 张图片因格式不支持或超过大小上限未显示。",
            skipped_images
        ));
    }
    if slides.is_empty() {
        return Err("该 .pptx 没有可读取的幻灯片".to_string());
    }

    Ok(PptDocumentData {
        path: Some(display_path.to_string_lossy().into_owned()),
        file_name: extract_file_name(display_path),
        source_format: source_format.to_string(),
        mode: mode.to_string(),
        notice,
        slide_width_emu: slide_w,
        slide_height_emu: slide_h,
        slides,
        file_modified_ms: file_modified_ms(display_path),
        warnings,
    })
}

fn file_url(path: &Path) -> String {
    let raw = path.to_string_lossy().replace('\\', "/");
    let mut out = String::from("file://");
    if !raw.starts_with('/') {
        out.push('/');
    }
    for byte in raw.bytes() {
        let c = byte as char;
        if c.is_ascii_alphanumeric() || matches!(c, '/' | ':' | '.' | '-' | '_' | '~') {
            out.push(c);
        } else {
            out.push_str(&format!("%{:02X}", byte));
        }
    }
    out
}

/// Convert .ppt -> .pptx with macros disabled, mirroring the .doc path:
/// LibreOffice (isolated macro-disabled profile), then PowerPoint/WPS COM
/// with AutomationSecurity=ForceDisable. Returns (converted, notes).
fn try_convert_ppt_to_pptx(ppt_path: &Path) -> (Option<PathBuf>, Vec<String>) {
    cleanup_stale_temp_dirs("liteoffice-ppt");
    let mut notes: Vec<String> = Vec::new();
    let work_dir = match create_private_temp_dir("liteoffice-ppt") {
        Ok(d) => d,
        Err(e) => return (None, vec![e]),
    };
    let out_file = work_dir.join("converted.pptx");

    for bin in soffice_candidates() {
        if !bin.is_file() {
            continue;
        }
        // Reuse the same macro-disabled profile approach as .doc.
        let profile = work_dir.join("lo-profile");
        let user = profile.join("user");
        if let Err(e) = fs::create_dir_all(&user) {
            notes.push(format!("创建转换配置目录失败: {}", e));
            break;
        }
        let xcu = r#"<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableActiveContent" oor:op="fuse"><value>true</value></prop></item>
</oor:items>
"#;
        if let Err(e) = fs::write(user.join("registrymodifications.xcu"), xcu) {
            notes.push(format!("写入转换安全配置失败: {}", e));
            break;
        }
        let mut cmd = Command::new(&bin);
        cmd.arg(format!("-env:UserInstallation={}", file_url(&profile)))
            .args([
                "--headless",
                "--norestore",
                "--nologo",
                "--convert-to",
                "pptx",
                "--outdir",
            ])
            .arg(&work_dir)
            .arg(ppt_path);
        #[cfg(target_os = "windows")]
        cmd.creation_flags(CREATE_NO_WINDOW);
        match run_with_timeout(cmd, CONVERT_TIMEOUT) {
            Ok(output) if output.success => {
                let stem = ppt_path.file_stem().and_then(|s| s.to_str()).unwrap_or("");
                let expected = work_dir.join(format!("{}.pptx", stem));
                if expected.is_file() && expected != out_file {
                    let _ = fs::rename(&expected, &out_file);
                }
                if !out_file.is_file() {
                    if let Ok(entries) = fs::read_dir(&work_dir) {
                        for entry in entries.flatten() {
                            let candidate = entry.path();
                            if candidate.extension().map(|e| e == "pptx").unwrap_or(false)
                                && candidate != out_file
                            {
                                let _ = fs::rename(&candidate, &out_file);
                                break;
                            }
                        }
                    }
                }
                let _ = fs::remove_dir_all(&profile);
                if out_file.is_file() {
                    return (Some(out_file), notes);
                }
                notes.push("LibreOffice 转换未生成文件".to_string());
            }
            Ok(output) => {
                notes.push(format!(
                    "LibreOffice 转换失败（退出码 {:?}）",
                    output.code
                ));
            }
            Err(e) => notes.push(format!("LibreOffice {}", e)),
        }
        let _ = fs::remove_dir_all(&profile);
        break;
    }

    #[cfg(target_os = "windows")]
    {
        let ps_exe = powershell_path();
        if ps_exe.is_file() {
            let src = ppt_path.to_string_lossy().replace('\'', "''");
            let dst = out_file.to_string_lossy().replace('\'', "''");
            // PpSaveAsFileType 24 = ppSaveAsOpenXMLPresentation (.pptx).
            let ps = format!(
                "$ErrorActionPreference='Stop'; \
$app=$null; \
foreach($prog_id in @('PowerPoint.Application','KWPP.Application','Wpp.Application')) {{ \
try {{ $existing = [System.Runtime.InteropServices.Marshal]::GetActiveObject($prog_id); \
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($existing); continue }} catch {{}} \
try {{ $app = New-Object -ComObject $prog_id; break }} catch {{}} \
}} \
if ($null -eq $app) {{ exit 2 }} \
try {{ \
try {{ $app.AutomationSecurity = 3 }} catch {{}} \
try {{ $app.DisplayAlerts = 1 }} catch {{}} \
$pres = $app.Presentations.Open('{src}', $true, $false, $false); \
try {{ $pres.SaveAs('{dst}', 24) }} finally {{ $pres.Close() }} \
}} finally {{ \
try {{ $app.Quit() }} catch {{}} \
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) \
}}",
                src = src,
                dst = dst
            );
            let mut cmd = Command::new(&ps_exe);
            cmd.args([
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                &ps,
            ])
            .creation_flags(CREATE_NO_WINDOW);
            match run_with_timeout(cmd, CONVERT_TIMEOUT) {
                Ok(output) if output.success && out_file.is_file() => {
                    return (Some(out_file), notes);
                }
                Ok(output) => {
                    let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
                    notes.push(if stderr.is_empty() {
                        format!("PowerPoint/WPS 转换失败（退出码 {:?}）", output.code)
                    } else {
                        format!("PowerPoint/WPS 转换失败: {}", stderr)
                    });
                }
                Err(e) => notes.push(format!("PowerPoint/WPS {}", e)),
            }
        }
    }

    let _ = fs::remove_dir_all(&work_dir);
    (None, notes)
}

fn open_ppt_inner(path: String) -> Result<PptDocumentData, String> {
    let path = validate_path_with_ext(&path, &["pptx", "ppt"])?;
    check_existing_file(&path, MAX_FILE_BYTES)?;
    match extension_of(&path).as_str() {
        "pptx" => load_pptx(
            &path,
            &path,
            "pptx",
            "pptx_native",
            Some("演示文稿为只读查看与打印模式，暂不支持编辑保存。".to_string()),
            Vec::new(),
        ),
        "ppt" => {
            let (converted, notes) = try_convert_ppt_to_pptx(&path);
            match converted {
                Some(converted_path) => {
                    let mut warnings = notes;
                    warnings.push("转换时已禁用宏。".to_string());
                    load_pptx(
                        &converted_path,
                        &path,
                        "ppt",
                        "ppt_converted",
                        Some(
                            "已通过本机 Office 转换引擎加载 .ppt（宏已禁用）；只读查看与打印。"
                                .to_string(),
                        ),
                        warnings,
                    )
                }
                None => Err(format!(
                    "本机未检测到可用的 PowerPoint/WPS/LibreOffice 转换引擎，无法打开旧版 .ppt 文件。请安装其中之一，或先将文件另存为 .pptx 后再打开。{}",
                    if notes.is_empty() {
                        String::new()
                    } else {
                        format!("（转换尝试结果：{}）", notes.join("；"))
                    }
                )),
            }
        }
        other => Err(format!("不支持的演示文稿格式: .{}", other)),
    }
}

#[tauri::command]
pub async fn open_ppt(path: String) -> Result<PptDocumentData, String> {
    run_blocking(move || open_ppt_inner(path)).await
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;
    use zip::write::SimpleFileOptions;

    const SLIDE1: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<p:cSld><p:spTree>
<p:sp><p:spPr><a:xfrm><a:off x="838200" y="365125"/><a:ext cx="10515600" cy="1325563"/></a:xfrm></p:spPr>
<p:txBody><a:bodyPr/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-CN" sz="4400" b="1"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill></a:rPr><a:t>标题文字</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:spPr><a:xfrm><a:off x="838200" y="2000000"/><a:ext cx="5000000" cy="3000000"/></a:xfrm><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>
<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="zh-CN" sz="1800"/><a:t>要点一</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:t>子要点</a:t></a:r></a:p></p:txBody></p:sp>
<p:pic><p:spPr><a:xfrm><a:off x="7000000" y="2000000"/><a:ext cx="3000000" cy="2000000"/></a:xfrm></p:spPr>
<p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic>
</p:spTree></p:cSld></p:sld>"#;

    #[test]
    fn parse_slide_shapes_text_and_image() {
        let shapes = parse_slide_xml(SLIDE1.as_bytes());
        assert_eq!(shapes.len(), 3);
        let title = &shapes[0];
        assert_eq!(title.x, 838200);
        assert_eq!(title.paragraphs.len(), 1);
        let run = &title.paragraphs[0].runs[0];
        assert_eq!(run.text, "标题文字");
        assert!(run.bold);
        assert_eq!(run.font_size, Some(44.0));
        assert_eq!(run.color.as_deref(), Some("#1F3864"));
        assert_eq!(title.paragraphs[0].align.as_deref(), Some("center"));

        let body = &shapes[1];
        assert_eq!(body.paragraphs.len(), 2);
        assert_eq!(body.paragraphs[1].level, 1);
        assert_eq!(body.fill_color.as_deref(), Some("#DDEBF7"));

        assert_eq!(shapes[2].image_rid.as_deref(), Some("rId2"));
    }

    #[test]
    fn resolve_target_rejects_remote_and_climbs() {
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "../media/image1.png").as_deref(),
            Some("ppt/media/image1.png")
        );
        assert_eq!(resolve_target("ppt/slides/slide1.xml", "https://x/y.png"), None);
        assert_eq!(resolve_target("ppt/slides/slide1.xml", "/etc/passwd"), None);
    }

    fn build_minimal_pptx() -> Vec<u8> {
        let mut buf = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(std::io::Cursor::new(&mut buf));
            let opts = SimpleFileOptions::default();
            let mut add = |zip: &mut zip::ZipWriter<_>, name: &str, data: &[u8]| {
                zip.start_file(name, opts).unwrap();
                zip.write_all(data).unwrap();
            };
            add(
                &mut zip,
                "[Content_Types].xml",
                br#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>"#,
            );
            add(
                &mut zip,
                "ppt/presentation.xml",
                br#"<?xml version="1.0"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldSz cx="12192000" cy="6858000"/><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>"#,
            );
            add(
                &mut zip,
                "ppt/_rels/presentation.xml.rels",
                br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#,
            );
            add(&mut zip, "ppt/slides/slide1.xml", SLIDE1.as_bytes());
            add(
                &mut zip,
                "ppt/slides/_rels/slide1.xml.rels",
                br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>"#,
            );
            // 1x1 transparent PNG.
            let png: [u8; 67] = [
                0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48,
                0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00,
                0x00, 0x1F, 0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78,
                0x9C, 0x63, 0x00, 0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00,
                0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
            ];
            add(&mut zip, "ppt/media/image1.png", &png);
            zip.finish().unwrap();
        }
        buf
    }

    #[test]
    fn load_minimal_pptx_end_to_end() {
        let dir = std::env::temp_dir().join(format!("liteoffice-ppt-test-{}", std::process::id()));
        fs::create_dir_all(&dir).unwrap();
        let path = dir.join("demo.pptx");
        fs::write(&path, build_minimal_pptx()).unwrap();
        let data = load_pptx(&path, &path, "pptx", "pptx_native", None, Vec::new()).unwrap();
        assert_eq!(data.slide_width_emu, 12_192_000);
        assert_eq!(data.slides.len(), 1);
        let shapes = &data.slides[0].shapes;
        assert_eq!(shapes.len(), 3);
        assert_eq!(shapes[0].kind, "text");
        assert!((shapes[0].x - 838200.0 / 12192000.0).abs() < 1e-9);
        assert_eq!(shapes[2].kind, "image");
        assert!(shapes[2]
            .image_data_uri
            .as_deref()
            .unwrap()
            .starts_with("data:image/png;base64,"));
        let _ = fs::remove_dir_all(&dir);
    }
}
