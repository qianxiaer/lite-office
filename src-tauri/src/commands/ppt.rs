//! PowerPoint (.pptx / .ppt) read-only viewing support.
//!
//! .pptx is parsed natively: the OOXML package is validated with the same
//! caps as .docx (entry count, uncompressed sizes, traversal names), then
//! slide XML is reduced to positioned shapes (text paragraphs with run
//! styling, pictures as data URIs, tables as cell text). Theme fonts,
//! bodyPr wrap/anchor/insets, normAutofit scaling and group transforms
//! are honored; layout masters, animations and SmartArt are not
//! reproduced. The frontend renders an approximation and says so.
//!
//! Legacy .ppt (OLE2 binary) has no safe pure-Rust parser here, so it goes
//! through the same conversion path as .doc: LibreOffice with a
//! macro-disabled profile first, then PowerPoint/WPS COM with
//! AutomationSecurity=ForceDisable on Windows. Without a converter the
//! open fails with an explicit message instead of a garbled view.
//!
//! Viewing only: no editing/saving. The UI states this up front.

#[cfg(target_os = "windows")]
use crate::commands::common::powershell_path;
use crate::commands::common::{
    check_existing_file, cleanup_stale_temp_dirs, create_private_temp_dir, extension_of,
    file_modified_ms, read_limited, run_blocking, run_with_timeout, soffice_candidates,
    validate_path_with_ext, validate_zip_package, MAX_FILE_BYTES, MAX_XML_BYTES,
};
use crate::models::{PptDocumentData, PptParagraph, PptRun, PptShape, PptSlide};
use base64::engine::general_purpose::STANDARD as BASE64;
use base64::Engine;
use quick_xml::events::{BytesStart, Event};
use quick_xml::reader::Reader;
use std::collections::HashMap;
use std::fs::{self, File};
use std::io::Read;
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
pub(crate) const MAX_SLIDES: usize = 500;
pub(crate) const MAX_SHAPES_PER_SLIDE: usize = 2000;
/// Deck-wide caps (per-slide caps alone would allow 500 x 2000 shapes and
/// unbounded text/table/IPC payload). Content past a cap is truncated
/// with a warning; what already loaded keeps working.
pub(crate) const MAX_SHAPES_TOTAL: usize = 20_000;
pub(crate) const MAX_PARAGRAPHS_PER_SHAPE: usize = 500;
pub(crate) const MAX_PARAGRAPHS_TOTAL: usize = 50_000;
pub(crate) const MAX_RUNS_PER_PARAGRAPH: usize = 256;
pub(crate) const MAX_RUN_CHARS: usize = 20_000;
pub(crate) const MAX_TEXT_BYTES_TOTAL: usize = 2_000_000;
pub(crate) const MAX_TABLE_ROWS_PER_SHAPE: usize = 500;
pub(crate) const MAX_TABLE_COLS: usize = 64;
pub(crate) const MAX_TABLE_CELL_CHARS: usize = 5_000;
pub(crate) const MAX_TABLE_CELLS_TOTAL: usize = 20_000;
pub(crate) const MAX_NOTES_CHARS: usize = 20_000;
const MAX_NOTES_LINES: usize = 500;
/// Cumulative slide/rels/notes XML read across the deck.
const MAX_SLIDE_XML_BYTES_TOTAL: u64 = 128 * 1024 * 1024;
/// Total embedded-image budget (raw bytes, unique images) across the
/// deck. Images past the budget are dropped with a warning; text keeps
/// working. The same image referenced many times counts once.
pub(crate) const MAX_IMAGE_TOTAL_BYTES: u64 = 32 * 1024 * 1024;
pub(crate) const MAX_IMAGE_BYTES: u64 = 16 * 1024 * 1024;
const MAX_IMAGE_SHAPES_TOTAL: usize = 2_000;
/// Pixel caps: a tiny compressed file can still declare e.g. 30000x30000
/// pixels and exhaust the webview when decoded, so dimensions from the
/// image header are checked before the image is handed to the frontend.
pub(crate) const MAX_IMAGE_DIMENSION: u32 = 8_192;
pub(crate) const MAX_IMAGE_PIXELS: u64 = 25_000_000;
pub(crate) const MAX_IMAGE_PIXELS_TOTAL: u64 = 60_000_000;
/// How much of an image entry is read up front to find its dimensions.
/// PNG/GIF/BMP/WebP carry them in the first bytes; JPEG SOF markers sit
/// after APP segments, hence the generous scan window.
const IMAGE_HEADER_SCAN_BYTES: u64 = 512 * 1024;
/// Geometry clamps. PowerPoint's own slide-size limit is 56 inches;
/// coordinates far outside the slide are clamped so a crafted deck
/// cannot hand the frontend absurd percentages / font sizes.
pub(crate) const MIN_SLIDE_EMU: i64 = 91_440; // 0.1 inch
pub(crate) const MAX_SLIDE_EMU: i64 = 56 * 914_400;
const MAX_COORD_EMU: i64 = 200_000_000;
pub(crate) const MIN_FONT_PT: f64 = 4.0;
pub(crate) const MAX_FONT_PT: f64 = 200.0;
const MAX_PARA_LEVEL: u32 = 8;
/// Default 16:9 slide size (EMU) when presentation.xml omits sldSz.
pub(crate) const DEFAULT_SLIDE_W: i64 = 12_192_000;
pub(crate) const DEFAULT_SLIDE_H: i64 = 6_858_000;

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

/// Percent-decode a relationship target (%20 -> space etc.). `+` stays a
/// literal plus (this is a package path, not a query string). Invalid
/// escapes / non-UTF-8 / control characters reject the target.
fn percent_decode(raw: &str) -> Option<String> {
    let bytes = raw.as_bytes();
    let mut out: Vec<u8> = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' {
            let hex = raw.get(i + 1..i + 3)?;
            out.push(u8::from_str_radix(hex, 16).ok()?);
            i += 3;
        } else {
            out.push(bytes[i]);
            i += 1;
        }
    }
    let decoded = String::from_utf8(out).ok()?;
    if decoded.chars().any(|c| c.is_control()) {
        return None;
    }
    Some(decoded)
}

/// Resolve a relationship target against its source part directory.
/// Handles package-absolute targets ("/ppt/media/image1.png", common in
/// decks from some generators) and percent-encoded names. Rejects
/// remote/scheme targets (external links are never followed) and any
/// ".." climb that would leave the package; the result is only ever
/// used as a zip entry name, never as a filesystem path.
fn resolve_target(source_part: &str, target: &str) -> Option<String> {
    // A fragment ("slide1.xml#...") is not part of the part name; a
    // literal '#' in a name arrives percent-encoded as %23.
    let target = target.split('#').next().unwrap_or("");
    let decoded = percent_decode(target.trim())?.replace('\\', "/");
    if decoded.is_empty() || decoded.starts_with("//") {
        return None;
    }
    // Scheme targets (https:, file:, mailto:, C: ...) are external.
    let mut chars = decoded.chars();
    if let Some(first) = chars.next() {
        if first.is_ascii_alphabetic() {
            let rest: String = chars.take_while(|c| *c != '/').collect();
            if rest.contains(':') {
                return None;
            }
        }
    }
    let mut parts: Vec<&str> = if decoded.starts_with('/') {
        // Package-absolute: resolve from the package root.
        Vec::new()
    } else {
        let mut dir: Vec<&str> = source_part.split('/').collect();
        dir.pop(); // drop file name, keep directory
        dir
    };
    for seg in decoded.trim_start_matches('/').split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop()?;
            }
            s if s.contains(':') => return None,
            s => parts.push(s),
        }
    }
    if parts.is_empty() {
        None
    } else {
        Some(parts.join("/"))
    }
}

/// Parse a .rels part into id -> resolved target path.
fn parse_rels(xml: &[u8], source_part: &str) -> (HashMap<String, String>, bool) {
    let mut map = HashMap::new();
    let mut malformed = false;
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
            Ok(Event::Eof) => break,
            Err(_) => {
                malformed = true;
                break;
            }
            _ => {}
        }
    }
    (map, malformed)
}

/// Slide order + size from ppt/presentation.xml and its rels.
fn parse_presentation(
    archive: &mut ZipArchive<File>,
) -> Result<(i64, i64, Vec<String>, Vec<String>), String> {
    let xml = read_entry(archive, "ppt/presentation.xml", MAX_XML_BYTES)?
        .ok_or_else(|| "该文件不是有效的 .pptx（缺少 ppt/presentation.xml）".to_string())?;
    let rels_xml =
        read_entry(archive, "ppt/_rels/presentation.xml.rels", MAX_XML_BYTES)?.unwrap_or_default();
    let (rels, rels_malformed) = parse_rels(&rels_xml, "ppt/presentation.xml");
    let mut warnings: Vec<String> = Vec::new();
    if rels_malformed {
        warnings.push("演示文稿关系部件 XML 损坏，部分幻灯片可能无法加载。".to_string());
    }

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
                            width = cx.clamp(MIN_SLIDE_EMU, MAX_SLIDE_EMU);
                        }
                    }
                    if let Some(cy) = attr(&e, b"cy").and_then(|v| v.parse::<i64>().ok()) {
                        if cy > 0 {
                            height = cy.clamp(MIN_SLIDE_EMU, MAX_SLIDE_EMU);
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
            Ok(Event::Eof) => break,
            Err(_) => {
                warnings.push("演示文稿主部件 XML 损坏，幻灯片列表可能不完整。".to_string());
                break;
            }
            _ => {}
        }
    }
    if slide_parts.is_empty() {
        return Err("该 .pptx 没有可读取的幻灯片".to_string());
    }
    Ok((width, height, slide_parts, warnings))
}

/// Run properties that can come from rPr itself or be inherited from
/// pPr/defRPr, endParaRPr or txBody/lstStyle level defaults.
#[derive(Default, Clone)]
struct RunDefaults {
    font_size: Option<f64>,
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<bool>,
    color: Option<String>,
    latin_font: Option<String>,
    east_asian_font: Option<String>,
}

#[derive(Default, Clone)]
struct ParaDefaults {
    run: RunDefaults,
    align: Option<String>,
    line_spacing: Option<f64>,
    line_spacing_pt: Option<f64>,
    space_before_pt: Option<f64>,
    space_after_pt: Option<f64>,
}

/// a:bodyPr: wrap mode, vertical anchor, text insets and the
/// normAutofit reduction PowerPoint already computed for this frame.
/// Ignoring fontScale renders autofit text at full size, which is how
/// a fitted one-line title ends up clipped at both slide edges.
#[derive(Clone)]
struct BodyProps {
    wrap_none: bool,
    anchor: Option<String>,
    inset_l: i64,
    inset_t: i64,
    inset_r: i64,
    inset_b: i64,
    font_scale: f64,
    ln_spc_reduction: f64,
    norm_autofit: bool,
}

impl Default for BodyProps {
    fn default() -> Self {
        // DrawingML default insets: 0.1" left/right, 0.05" top/bottom.
        Self {
            wrap_none: false,
            anchor: None,
            inset_l: 91_440,
            inset_t: 45_720,
            inset_r: 91_440,
            inset_b: 45_720,
            font_scale: 1.0,
            ln_spc_reduction: 0.0,
            norm_autofit: false,
        }
    }
}

/// Theme font scheme (ppt/theme/theme1.xml) for resolving +mj-ea /
/// +mn-lt style typeface tokens. Without this, decks that rely on the
/// theme (most of them) lose their East Asian font entirely.
#[derive(Default, Clone)]
struct ThemeFonts {
    major_latin: Option<String>,
    major_ea: Option<String>,
    minor_latin: Option<String>,
    minor_ea: Option<String>,
}

impl ThemeFonts {
    fn resolve(&self, typeface: &str) -> Option<String> {
        match typeface {
            "+mj-lt" => self.major_latin.clone(),
            "+mj-ea" | "+mj-cs" => self.major_ea.clone(),
            "+mn-lt" => self.minor_latin.clone(),
            "+mn-ea" | "+mn-cs" => self.minor_ea.clone(),
            other => sanitize_typeface(other),
        }
    }
}

/// Typeface names go into a CSS font-family stack on the frontend;
/// keep only plausible font-name characters.
fn sanitize_typeface(raw: &str) -> Option<String> {
    let name = raw.trim();
    if name.is_empty() || name.chars().count() > 64 {
        return None;
    }
    if name.chars().any(|c| {
        c.is_control()
            || matches!(
                c,
                '"' | '\'' | ';' | '{' | '}' | '<' | '>' | '(' | ')' | '\\'
            )
    }) {
        return None;
    }
    Some(name.to_string())
}

fn parse_theme_fonts(xml: &[u8]) -> ThemeFonts {
    let mut theme = ThemeFonts::default();
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(true);
    let mut section: Option<&'static str> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.name().local_name().as_ref() {
                b"majorFont" => section = Some("major"),
                b"minorFont" => section = Some("minor"),
                b"latin" | b"ea" => {
                    if let (Some(sec), Some(face)) = (
                        section,
                        attr(&e, b"typeface").and_then(|v| sanitize_typeface(&v)),
                    ) {
                        let slot = match (sec, e.name().local_name().as_ref()) {
                            ("major", b"latin") => &mut theme.major_latin,
                            ("major", _) => &mut theme.major_ea,
                            ("minor", b"latin") => &mut theme.minor_latin,
                            _ => &mut theme.minor_ea,
                        };
                        if slot.is_none() {
                            *slot = Some(face);
                        }
                    }
                }
                _ => {}
            },
            Ok(Event::End(e)) => {
                if matches!(e.name().local_name().as_ref(), b"majorFont" | b"minorFont") {
                    section = None;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    theme
}

#[derive(Default)]
struct ShapeBuilder {
    x: i64,
    y: i64,
    w: i64,
    h: i64,
    has_xfrm: bool,
    /// Group shape (p:grpSp): children use chOff/chExt child space and
    /// must be mapped through off/ext, font sizes scaled likewise.
    is_group: bool,
    ch_x: i64,
    ch_y: i64,
    ch_w: i64,
    ch_h: i64,
    has_ch: bool,
    body: BodyProps,
    lst_defaults: HashMap<u32, ParaDefaults>,
    paragraphs: Vec<PptParagraph>,
    image_rid: Option<String>,
    table_rows: Vec<Vec<String>>,
    fill_color: Option<String>,
    border_color: Option<String>,
    border_width_pt: Option<f64>,
    shape_preset: Option<String>,
    /// Placeholder type from <p:ph type="..."/> (title/body/...), when
    /// this shape is a layout placeholder. Placeholders often carry no
    /// xfrm of their own (position lives in the layout, which we do not
    /// reproduce), so this drives the default placement fallback.
    placeholder_type: Option<String>,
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

/// Non-fatal problems found while parsing one part, aggregated into a
/// single user-facing warning by the caller instead of being swallowed.
#[derive(Default)]
struct ParseIssues {
    /// XML was malformed/truncated; content may be incomplete.
    malformed: bool,
    /// A size/count cap cut content off.
    truncated: bool,
    /// Slide contains timing/animations or transitions.
    has_timing_or_transition: bool,
}

fn clamp_coord(v: i64) -> i64 {
    v.clamp(-MAX_COORD_EMU, MAX_COORD_EMU)
}

fn apply_off(top: &mut ShapeBuilder, e: &BytesStart) {
    if !top.has_xfrm {
        top.x = clamp_coord(attr(e, b"x").and_then(|v| v.parse().ok()).unwrap_or(0));
        top.y = clamp_coord(attr(e, b"y").and_then(|v| v.parse().ok()).unwrap_or(0));
    }
}

fn apply_ext(top: &mut ShapeBuilder, e: &BytesStart) {
    if !top.has_xfrm {
        top.w = attr(e, b"cx")
            .and_then(|v| v.parse::<i64>().ok())
            .unwrap_or(0)
            .clamp(0, MAX_COORD_EMU);
        top.h = attr(e, b"cy")
            .and_then(|v| v.parse::<i64>().ok())
            .unwrap_or(0)
            .clamp(0, MAX_COORD_EMU);
        top.has_xfrm = true;
    }
}

fn apply_ch_off(top: &mut ShapeBuilder, e: &BytesStart) {
    top.ch_x = clamp_coord(attr(e, b"x").and_then(|v| v.parse().ok()).unwrap_or(0));
    top.ch_y = clamp_coord(attr(e, b"y").and_then(|v| v.parse().ok()).unwrap_or(0));
}

fn apply_ch_ext(top: &mut ShapeBuilder, e: &BytesStart) {
    top.ch_w = attr(e, b"cx")
        .and_then(|v| v.parse::<i64>().ok())
        .unwrap_or(0)
        .clamp(0, MAX_COORD_EMU);
    top.ch_h = attr(e, b"cy")
        .and_then(|v| v.parse::<i64>().ok())
        .unwrap_or(0)
        .clamp(0, MAX_COORD_EMU);
    top.has_ch = top.ch_w > 0 && top.ch_h > 0;
}

fn apply_body_pr(top: &mut ShapeBuilder, e: &BytesStart) {
    let body = &mut top.body;
    body.wrap_none = attr(e, b"wrap").as_deref() == Some("none");
    body.anchor = match attr(e, b"anchor").as_deref() {
        Some("ctr") => Some("middle".to_string()),
        Some("b") => Some("bottom".to_string()),
        Some("t") => Some("top".to_string()),
        _ => None,
    };
    let inset = |name: &[u8], cur: i64| {
        attr(e, name)
            .and_then(|v| v.parse::<i64>().ok())
            .map(|v| v.clamp(0, MAX_COORD_EMU))
            .unwrap_or(cur)
    };
    body.inset_l = inset(b"lIns", body.inset_l);
    body.inset_t = inset(b"tIns", body.inset_t);
    body.inset_r = inset(b"rIns", body.inset_r);
    body.inset_b = inset(b"bIns", body.inset_b);
}

fn apply_norm_autofit(top: &mut ShapeBuilder, e: &BytesStart) {
    // fontScale / lnSpcReduction are in 1000ths of a percent:
    // 100000 = 100%, 70000 = text already shrunk to 70% by PowerPoint.
    let pct = |name: &[u8]| {
        attr(e, name)
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| v.is_finite())
            .map(|v| v / 100_000.0)
    };
    top.body.norm_autofit = true;
    if let Some(scale) = pct(b"fontScale") {
        top.body.font_scale = scale.clamp(0.1, 1.0);
    }
    if let Some(reduction) = pct(b"lnSpcReduction") {
        top.body.ln_spc_reduction = reduction.clamp(0.0, 0.9);
    }
}

fn apply_blip(top: &mut ShapeBuilder, e: &BytesStart) {
    let rid = e
        .attributes()
        .flatten()
        .find(|a| a.key.local_name().as_ref() == b"embed")
        .map(|a| String::from_utf8_lossy(&a.value).into_owned());
    if let Some(rid) = rid {
        top.image_rid = Some(rid);
    }
}

/// rPr/defRPr/endParaRPr attributes. Only attributes actually present
/// are recorded, so inheritance can tell "explicitly off" from absent.
fn parse_rpr_attrs(e: &BytesStart) -> RunDefaults {
    let flag = |name: &[u8]| match attr(e, name).as_deref() {
        Some("1") | Some("true") => Some(true),
        Some("0") | Some("false") => Some(false),
        _ => None,
    };
    let underline = match attr(e, b"u").as_deref() {
        Some("none") => Some(false),
        Some(v) if !v.is_empty() => Some(true),
        _ => None,
    };
    RunDefaults {
        // sz is in hundredths of a point; clamp instead of trusting it.
        font_size: attr(e, b"sz")
            .and_then(|v| v.parse::<f64>().ok())
            .filter(|v| v.is_finite() && *v > 0.0)
            .map(|v| (v / 100.0).clamp(MIN_FONT_PT, MAX_FONT_PT)),
        bold: flag(b"b"),
        italic: flag(b"i"),
        underline,
        ..Default::default()
    }
}

fn merge_run_defaults(dst: &mut RunDefaults, src: RunDefaults) {
    if src.font_size.is_some() {
        dst.font_size = src.font_size;
    }
    if src.bold.is_some() {
        dst.bold = src.bold;
    }
    if src.italic.is_some() {
        dst.italic = src.italic;
    }
    if src.underline.is_some() {
        dst.underline = src.underline;
    }
}

/// Fill a run's missing properties from inherited defaults (first
/// source that declares each property wins, caller orders sources).
fn inherit_run(
    run: &mut PptRun,
    defaults: &RunDefaults,
    bold_set: bool,
    italic_set: bool,
    underline_set: bool,
) {
    if run.font_size.is_none() {
        run.font_size = defaults.font_size;
    }
    if run.color.is_none() {
        run.color = defaults.color.clone();
    }
    if run.latin_font.is_none() {
        run.latin_font = defaults.latin_font.clone();
    }
    if run.east_asian_font.is_none() {
        run.east_asian_font = defaults.east_asian_font.clone();
    }
    if !bold_set {
        if let Some(b) = defaults.bold {
            run.bold = b;
        }
    }
    if !italic_set {
        if let Some(i) = defaults.italic {
            run.italic = i;
        }
    }
    if !underline_set {
        if let Some(u) = defaults.underline {
            run.underline = u;
        }
    }
}

fn apply_ppr(para: &mut PptParagraph, e: &BytesStart) {
    para.level = attr(e, b"lvl")
        .and_then(|v| v.parse::<u32>().ok())
        .unwrap_or(0)
        .min(MAX_PARA_LEVEL);
    if let Some(a) = attr(e, b"algn") {
        para.align = Some(match a.as_str() {
            "ctr" => "center".to_string(),
            "r" => "right".to_string(),
            "just" => "justify".to_string(),
            _ => "left".to_string(),
        });
    }
}

/// Which properties element latin/ea/srgbClr children currently
/// belong to.
#[derive(Clone, Copy, PartialEq)]
enum RprTarget {
    Run,
    ParaDef,
    EndPara,
    Lst,
}

#[derive(Clone, Copy, PartialEq)]
enum SpacingTarget {
    Line,
    Before,
    After,
}

/// Parse one slide XML into shapes. Group shapes (p:grpSp) are
/// flattened through their chOff/chExt -> off/ext transform (child
/// geometry and font sizes scaled), bodyPr wrap/anchor/insets and
/// normAutofit are recorded, and run fonts resolve latin/ea typefaces
/// (theme tokens included) with defRPr/lstStyle inheritance.
/// mc:AlternateContent renders only its mc:Choice branch; the mc:Fallback
/// duplicate is skipped so shapes do not render twice.
fn parse_slide_xml(xml: &[u8], theme: &ThemeFonts) -> (Vec<ShapeBuilder>, Option<String>, ParseIssues) {
    let mut shapes: Vec<ShapeBuilder> = Vec::new();
    let mut issues = ParseIssues::default();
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
    // Fill color context: solidFill directly under spPr (not run props or ln).
    let mut fill_depth: Option<usize> = None;
    let mut in_bg = 0usize;
    let mut bg_fill_depth: Option<usize> = None;
    let mut slide_bg_color: Option<String> = None;
    let mut in_ln_depth: Option<usize> = None;
    let mut depth = 0usize;
    // AlternateContent: depth of open AlternateContent elements, and the
    // depth at which a Fallback subtree being skipped started.
    let mut alt_content_depth = 0usize;
    let mut skip_fallback_depth: Option<usize> = None;
    // bodyPr / lstStyle / paragraph-default contexts.
    let mut in_body_pr = 0usize;
    let mut in_lst_style = 0usize;
    let mut lst_level: Option<u32> = None;
    let mut rpr_target: Option<RprTarget> = None;
    let mut spacing_target: Option<SpacingTarget> = None;
    let mut cur_para_def = ParaDefaults::default();
    let mut cur_end_para = RunDefaults::default();
    let mut cur_run_bold_set = false;
    let mut cur_run_italic_set = false;
    let mut cur_run_underline_set = false;

    // <a:br/> is a line break inside a paragraph; keep it as '\n' (the
    // frontend renders run text with pre-wrap).
    macro_rules! push_break {
        () => {
            if let Some(cell) = cur_cell.as_mut() {
                if cell.len() < MAX_TABLE_CELL_CHARS {
                    cell.push('\n');
                }
            } else if let Some(run) = cur_run.as_mut() {
                if run.text.len() < MAX_RUN_CHARS {
                    run.text.push('\n');
                }
            } else if let Some(para) = cur_para.as_mut() {
                para.runs.push(PptRun {
                    text: "\n".to_string(),
                    ..Default::default()
                });
            }
        };
    }

    // latin/ea typeface and lnSpc/spcBef/spcAft values appear as both
    // Start and Empty events; macros keep one copy of the routing.
    macro_rules! apply_typeface {
        ($e:expr, $local:ident) => {{
            if let Some(face) = attr(&$e, b"typeface").and_then(|v| theme.resolve(&v)) {
                let is_latin = $local.as_slice() == b"latin";
                match rpr_target {
                    Some(RprTarget::Run) => {
                        if let Some(run) = cur_run.as_mut() {
                            if is_latin {
                                run.latin_font = Some(face);
                            } else {
                                run.east_asian_font = Some(face);
                            }
                        }
                    }
                    Some(RprTarget::ParaDef) => {
                        if is_latin {
                            cur_para_def.run.latin_font = Some(face);
                        } else {
                            cur_para_def.run.east_asian_font = Some(face);
                        }
                    }
                    Some(RprTarget::EndPara) => {
                        if is_latin {
                            cur_end_para.latin_font = Some(face);
                        } else {
                            cur_end_para.east_asian_font = Some(face);
                        }
                    }
                    Some(RprTarget::Lst) => {
                        if let (Some(top), Some(level)) = (stack.last_mut(), lst_level) {
                            let run = &mut top.lst_defaults.entry(level).or_default().run;
                            if is_latin {
                                run.latin_font = Some(face);
                            } else {
                                run.east_asian_font = Some(face);
                            }
                        }
                    }
                    None => {}
                }
            }
        }};
    }
    macro_rules! apply_spacing {
        ($e:expr, $local:ident) => {{
            if let (Some(target), Some(val)) = (
                spacing_target,
                attr(&$e, b"val").and_then(|v| v.parse::<f64>().ok()),
            ) {
                let is_pct = $local.as_slice() == b"spcPct";
                // Resolve into the lstStyle level defaults
                // or the current paragraph defaults.
                let defaults: Option<&mut ParaDefaults> = if in_lst_style > 0 {
                    match (stack.last_mut(), lst_level) {
                        (Some(top), Some(level)) => {
                            Some(top.lst_defaults.entry(level).or_default())
                        }
                        _ => None,
                    }
                } else {
                    Some(&mut cur_para_def)
                };
                if let Some(d) = defaults {
                    match (target, is_pct) {
                        (SpacingTarget::Line, true) => {
                            d.line_spacing = Some((val / 100_000.0).clamp(0.5, 3.0))
                        }
                        (SpacingTarget::Line, false) => {
                            d.line_spacing_pt = Some((val / 100.0).clamp(1.0, 400.0))
                        }
                        (SpacingTarget::Before, false) => {
                            d.space_before_pt = Some((val / 100.0).clamp(0.0, 200.0))
                        }
                        (SpacingTarget::After, false) => {
                            d.space_after_pt = Some((val / 100.0).clamp(0.0, 200.0))
                        }
                        _ => {}
                    }
                }
            }
        }};
    }

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                depth += 1;
                if skip_fallback_depth.is_some() {
                    continue;
                }
                let local = e.name().local_name().as_ref().to_vec();
                if local.as_slice() == b"Fallback" && alt_content_depth > 0 {
                    skip_fallback_depth = Some(depth);
                    continue;
                }
                match local.as_slice() {
                    b"AlternateContent" => alt_content_depth += 1,
                    b"sp" | b"pic" | b"graphicFrame" | b"cxnSp" => {
                        stack.push(ShapeBuilder::default());
                    }
                    b"grpSp" => {
                        stack.push(ShapeBuilder {
                            is_group: true,
                            ..Default::default()
                        });
                    }
                    b"chOff" => {
                        if let Some(top) = stack.last_mut() {
                            apply_ch_off(top, &e);
                        }
                    }
                    b"chExt" => {
                        if let Some(top) = stack.last_mut() {
                            apply_ch_ext(top, &e);
                        }
                    }
                    b"bodyPr" if in_txbody > 0 => {
                        in_body_pr += 1;
                        if let Some(top) = stack.last_mut() {
                            apply_body_pr(top, &e);
                        }
                    }
                    b"normAutofit" if in_body_pr > 0 => {
                        if let Some(top) = stack.last_mut() {
                            apply_norm_autofit(top, &e);
                        }
                    }
                    b"spAutoFit" | b"noAutofit" if in_body_pr > 0 => {
                        if let Some(top) = stack.last_mut() {
                            top.body.norm_autofit = false;
                            top.body.font_scale = 1.0;
                            top.body.ln_spc_reduction = 0.0;
                        }
                    }
                    b"lstStyle" if in_txbody > 0 => in_lst_style += 1,
                    b"defRPr" if in_txbody > 0 => {
                        let attrs = parse_rpr_attrs(&e);
                        if in_lst_style > 0 {
                            rpr_target = Some(RprTarget::Lst);
                            if let (Some(top), Some(level)) = (stack.last_mut(), lst_level) {
                                merge_run_defaults(
                                    &mut top.lst_defaults.entry(level).or_default().run,
                                    attrs,
                                );
                            }
                        } else {
                            rpr_target = Some(RprTarget::ParaDef);
                            merge_run_defaults(&mut cur_para_def.run, attrs);
                        }
                    }
                    b"endParaRPr" if in_txbody > 0 => {
                        rpr_target = Some(RprTarget::EndPara);
                        merge_run_defaults(&mut cur_end_para, parse_rpr_attrs(&e));
                    }
                    b"latin" | b"ea" if in_txbody > 0 => apply_typeface!(e, local),
                    b"lnSpc" if in_txbody > 0 => spacing_target = Some(SpacingTarget::Line),
                    b"spcBef" if in_txbody > 0 => spacing_target = Some(SpacingTarget::Before),
                    b"spcAft" if in_txbody > 0 => spacing_target = Some(SpacingTarget::After),
                    b"spcPct" | b"spcPts" if in_txbody > 0 => apply_spacing!(e, local),
                    b"ph" => {
                        if let Some(top) = stack.last_mut() {
                            top.placeholder_type =
                                Some(attr(&e, b"type").unwrap_or_else(|| "body".to_string()));
                        }
                    }
                    b"off" => {
                        if let Some(top) = stack.last_mut() {
                            apply_off(top, &e);
                        }
                    }
                    b"ext" => {
                        if let Some(top) = stack.last_mut() {
                            apply_ext(top, &e);
                        }
                    }
                    b"blip" => {
                        if let Some(top) = stack.last_mut() {
                            apply_blip(top, &e);
                        }
                    }
                    b"bg" if stack.is_empty() => in_bg += 1,
                    b"timing" | b"transition" => issues.has_timing_or_transition = true,
                    b"ln" if in_txbody == 0 && !stack.is_empty() && in_ln_depth.is_none() => {
                        in_ln_depth = Some(depth);
                        if let Some(top) = stack.last_mut() {
                            if let Some(w_emu) = attr(&e, b"w").and_then(|v| v.parse::<f64>().ok())
                            {
                                if w_emu.is_finite() && w_emu > 0.0 {
                                    top.border_width_pt =
                                        Some((w_emu / 12_700.0).clamp(0.25, 24.0));
                                }
                            }
                        }
                    }
                    b"noFill" if in_ln_depth.is_some() => {
                        if let Some(top) = stack.last_mut() {
                            top.border_color = None;
                            top.border_width_pt = None;
                        }
                    }
                    b"prstGeom" if in_txbody == 0 && !stack.is_empty() => {
                        if let Some(prst) = attr(&e, b"prst") {
                            if matches!(prst.as_str(), "rect" | "roundRect" | "ellipse") {
                                if let Some(top) = stack.last_mut() {
                                    if top.shape_preset.is_none() {
                                        top.shape_preset = Some(prst);
                                    }
                                }
                            }
                        }
                    }
                    b"solidFill" => {
                        if in_bg > 0 && stack.is_empty() {
                            bg_fill_depth = Some(depth);
                        } else if in_txbody == 0 && in_ln_depth.is_none() {
                            fill_depth = Some(depth);
                        }
                    }
                    b"srgbClr" => {
                        if matches!(
                            rpr_target,
                            Some(RprTarget::ParaDef | RprTarget::EndPara | RprTarget::Lst)
                        ) {
                            let color = srgb_color(&e);
                            match rpr_target {
                                Some(RprTarget::ParaDef) => {
                                    if cur_para_def.run.color.is_none() {
                                        cur_para_def.run.color = color;
                                    }
                                }
                                Some(RprTarget::EndPara) => {
                                    if cur_end_para.color.is_none() {
                                        cur_end_para.color = color;
                                    }
                                }
                                _ => {
                                    if let (Some(top), Some(level)) = (stack.last_mut(), lst_level)
                                    {
                                        let run =
                                            &mut top.lst_defaults.entry(level).or_default().run;
                                        if run.color.is_none() {
                                            run.color = color;
                                        }
                                    }
                                }
                            }
                        } else if let Some(run) = cur_run.as_mut() {
                            if run.color.is_none() {
                                run.color = srgb_color(&e);
                            }
                        } else if in_ln_depth.is_some() {
                            if let Some(top) = stack.last_mut() {
                                if top.border_color.is_none() {
                                    if let Some(c) = srgb_color(&e) {
                                        top.border_color = Some(c);
                                        if top.border_width_pt.is_none() {
                                            top.border_width_pt = Some(1.0);
                                        }
                                    }
                                }
                            }
                        } else if bg_fill_depth.is_some() {
                            if slide_bg_color.is_none() {
                                slide_bg_color = srgb_color(&e);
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
                    _ if in_lst_style > 0
                        && local.len() == 7
                        && local.starts_with(b"lvl")
                        && local.ends_with(b"pPr") =>
                    {
                        lst_level = local[3]
                            .checked_sub(b'1')
                            .map(|n| (n as u32).min(MAX_PARA_LEVEL));
                        if let (Some(top), Some(level)) = (stack.last_mut(), lst_level) {
                            let entry = top.lst_defaults.entry(level).or_default();
                            if let Some(a) = attr(&e, b"algn") {
                                entry.align = Some(match a.as_str() {
                                    "ctr" => "center".to_string(),
                                    "r" => "right".to_string(),
                                    "just" => "justify".to_string(),
                                    _ => "left".to_string(),
                                });
                            }
                        }
                    }
                    b"tbl" => in_table += 1,
                    b"tr" if in_table > 0 => cur_row = Vec::new(),
                    b"tc" if in_table > 0 => cur_cell = Some(String::new()),
                    b"p" if in_txbody > 0 && in_lst_style == 0 => {
                        cur_para_def = ParaDefaults::default();
                        cur_end_para = RunDefaults::default();
                        cur_para = Some(PptParagraph {
                            runs: Vec::new(),
                            align: None,
                            level: 0,
                            line_spacing: None,
                            space_before_pt: None,
                            space_after_pt: None,
                        });
                    }
                    b"pPr" if in_txbody > 0 => {
                        if let Some(para) = cur_para.as_mut() {
                            apply_ppr(para, &e);
                        }
                    }
                    b"r" if in_txbody > 0 => {
                        cur_run_bold_set = false;
                        cur_run_italic_set = false;
                        cur_run_underline_set = false;
                        cur_run = Some(PptRun {
                            text: String::new(),
                            ..Default::default()
                        });
                    }
                    b"rPr" if in_txbody > 0 => {
                        rpr_target = Some(RprTarget::Run);
                        let attrs = parse_rpr_attrs(&e);
                        cur_run_bold_set = attrs.bold.is_some();
                        cur_run_italic_set = attrs.italic.is_some();
                        cur_run_underline_set = attrs.underline.is_some();
                        if let Some(run) = cur_run.as_mut() {
                            run.bold = attrs.bold.unwrap_or(false);
                            run.italic = attrs.italic.unwrap_or(false);
                            run.underline = attrs.underline.unwrap_or(false);
                            run.font_size = attrs.font_size;
                        }
                    }
                    b"t" if in_txbody > 0 => in_run_text = true,
                    b"br" if in_txbody > 0 => push_break!(),
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                if skip_fallback_depth.is_some() {
                    continue;
                }
                // Self-closing variants of the leaf elements we care about.
                let local = e.name().local_name().as_ref().to_vec();
                match local.as_slice() {
                    b"off" => {
                        if let Some(top) = stack.last_mut() {
                            apply_off(top, &e);
                        }
                    }
                    b"ext" => {
                        if let Some(top) = stack.last_mut() {
                            apply_ext(top, &e);
                        }
                    }
                    b"blip" => {
                        if let Some(top) = stack.last_mut() {
                            apply_blip(top, &e);
                        }
                    }
                    b"ph" => {
                        if let Some(top) = stack.last_mut() {
                            top.placeholder_type =
                                Some(attr(&e, b"type").unwrap_or_else(|| "body".to_string()));
                        }
                    }
                    b"br" if in_txbody > 0 => push_break!(),
                    b"timing" | b"transition" => issues.has_timing_or_transition = true,
                    b"noFill" if in_ln_depth.is_some() => {
                        if let Some(top) = stack.last_mut() {
                            top.border_color = None;
                            top.border_width_pt = None;
                        }
                    }
                    b"prstGeom" if in_txbody == 0 && !stack.is_empty() => {
                        if let Some(prst) = attr(&e, b"prst") {
                            if matches!(prst.as_str(), "rect" | "roundRect" | "ellipse") {
                                if let Some(top) = stack.last_mut() {
                                    if top.shape_preset.is_none() {
                                        top.shape_preset = Some(prst);
                                    }
                                }
                            }
                        }
                    }
                    b"srgbClr" => {
                        if matches!(
                            rpr_target,
                            Some(RprTarget::ParaDef | RprTarget::EndPara | RprTarget::Lst)
                        ) {
                            let color = srgb_color(&e);
                            match rpr_target {
                                Some(RprTarget::ParaDef) => {
                                    if cur_para_def.run.color.is_none() {
                                        cur_para_def.run.color = color;
                                    }
                                }
                                Some(RprTarget::EndPara) => {
                                    if cur_end_para.color.is_none() {
                                        cur_end_para.color = color;
                                    }
                                }
                                _ => {
                                    if let (Some(top), Some(level)) = (stack.last_mut(), lst_level)
                                    {
                                        let run =
                                            &mut top.lst_defaults.entry(level).or_default().run;
                                        if run.color.is_none() {
                                            run.color = color;
                                        }
                                    }
                                }
                            }
                        } else if let Some(run) = cur_run.as_mut() {
                            if run.color.is_none() {
                                run.color = srgb_color(&e);
                            }
                        } else if in_ln_depth.is_some() {
                            if let Some(top) = stack.last_mut() {
                                if top.border_color.is_none() {
                                    if let Some(c) = srgb_color(&e) {
                                        top.border_color = Some(c);
                                        if top.border_width_pt.is_none() {
                                            top.border_width_pt = Some(1.0);
                                        }
                                    }
                                }
                            }
                        } else if bg_fill_depth.is_some() {
                            if slide_bg_color.is_none() {
                                slide_bg_color = srgb_color(&e);
                            }
                        } else if fill_depth.is_some() {
                            if let Some(top) = stack.last_mut() {
                                if top.fill_color.is_none() {
                                    top.fill_color = srgb_color(&e);
                                }
                            }
                        }
                    }
                    b"rPr" if in_txbody > 0 => {
                        let attrs = parse_rpr_attrs(&e);
                        cur_run_bold_set = attrs.bold.is_some();
                        cur_run_italic_set = attrs.italic.is_some();
                        cur_run_underline_set = attrs.underline.is_some();
                        if let Some(run) = cur_run.as_mut() {
                            run.bold = attrs.bold.unwrap_or(false);
                            run.italic = attrs.italic.unwrap_or(false);
                            run.underline = attrs.underline.unwrap_or(false);
                            run.font_size = attrs.font_size;
                        }
                    }
                    b"pPr" if in_txbody > 0 => {
                        if let Some(para) = cur_para.as_mut() {
                            apply_ppr(para, &e);
                        }
                    }
                    b"chOff" => {
                        if let Some(top) = stack.last_mut() {
                            apply_ch_off(top, &e);
                        }
                    }
                    b"chExt" => {
                        if let Some(top) = stack.last_mut() {
                            apply_ch_ext(top, &e);
                        }
                    }
                    b"bodyPr" if in_txbody > 0 => {
                        if let Some(top) = stack.last_mut() {
                            apply_body_pr(top, &e);
                        }
                    }
                    b"normAutofit" if in_body_pr > 0 => {
                        if let Some(top) = stack.last_mut() {
                            apply_norm_autofit(top, &e);
                        }
                    }
                    b"spAutoFit" | b"noAutofit" if in_body_pr > 0 => {
                        if let Some(top) = stack.last_mut() {
                            top.body.norm_autofit = false;
                            top.body.font_scale = 1.0;
                            top.body.ln_spc_reduction = 0.0;
                        }
                    }
                    b"defRPr" if in_txbody > 0 => {
                        let attrs = parse_rpr_attrs(&e);
                        if in_lst_style > 0 {
                            if let (Some(top), Some(level)) = (stack.last_mut(), lst_level) {
                                merge_run_defaults(
                                    &mut top.lst_defaults.entry(level).or_default().run,
                                    attrs,
                                );
                            }
                        } else {
                            merge_run_defaults(&mut cur_para_def.run, attrs);
                        }
                    }
                    b"endParaRPr" if in_txbody > 0 => {
                        merge_run_defaults(&mut cur_end_para, parse_rpr_attrs(&e));
                    }
                    b"latin" | b"ea" if in_txbody > 0 => apply_typeface!(e, local),
                    b"spcPct" | b"spcPts" if in_txbody > 0 => apply_spacing!(e, local),
                    _ if in_lst_style > 0
                        && local.len() == 7
                        && local.starts_with(b"lvl")
                        && local.ends_with(b"pPr") =>
                    {
                        let level = local[3]
                            .checked_sub(b'1')
                            .map(|n| (n as u32).min(MAX_PARA_LEVEL));
                        if let (Some(top), Some(level)) = (stack.last_mut(), level) {
                            let entry = top.lst_defaults.entry(level).or_default();
                            if let Some(a) = attr(&e, b"algn") {
                                entry.align = Some(match a.as_str() {
                                    "ctr" => "center".to_string(),
                                    "r" => "right".to_string(),
                                    "just" => "justify".to_string(),
                                    _ => "left".to_string(),
                                });
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(t)) => {
                if skip_fallback_depth.is_some() {
                    continue;
                }
                if in_run_text {
                    match t.unescape() {
                        Ok(text) => {
                            if let Some(cell) = cur_cell.as_mut() {
                                if cell.len() + text.len() <= MAX_TABLE_CELL_CHARS {
                                    cell.push_str(&text);
                                } else {
                                    issues.truncated = true;
                                }
                            } else if let Some(run) = cur_run.as_mut() {
                                if run.text.len() + text.len() <= MAX_RUN_CHARS {
                                    run.text.push_str(&text);
                                } else {
                                    issues.truncated = true;
                                }
                            }
                        }
                        Err(_) => issues.malformed = true,
                    }
                }
            }
            Ok(Event::End(e)) => {
                let local = e.name().local_name().as_ref().to_vec();
                if let Some(skip_depth) = skip_fallback_depth {
                    if depth == skip_depth && local.as_slice() == b"Fallback" {
                        skip_fallback_depth = None;
                    }
                    depth = depth.saturating_sub(1);
                    continue;
                }
                match local.as_slice() {
                    b"AlternateContent" => alt_content_depth = alt_content_depth.saturating_sub(1),
                    b"grpSp" => {
                        // Children were already mapped through this
                        // group's transform when they closed.
                        stack.pop();
                    }
                    b"sp" | b"pic" | b"graphicFrame" | b"cxnSp" => {
                        if let Some(mut done) = stack.pop() {
                            // Map child-space geometry through ancestor
                            // groups, innermost first; font sizes and
                            // insets scale with the group.
                            for group in stack.iter().rev() {
                                if !group.is_group || !group.has_ch || !group.has_xfrm {
                                    continue;
                                }
                                let sx = group.w as f64 / group.ch_w as f64;
                                let sy = group.h as f64 / group.ch_h as f64;
                                if !sx.is_finite() || !sy.is_finite() || sx <= 0.0 || sy <= 0.0 {
                                    continue;
                                }
                                done.x = clamp_coord(
                                    group.x + ((done.x - group.ch_x) as f64 * sx) as i64,
                                );
                                done.y = clamp_coord(
                                    group.y + ((done.y - group.ch_y) as f64 * sy) as i64,
                                );
                                done.w = ((done.w as f64 * sx) as i64).clamp(0, MAX_COORD_EMU);
                                done.h = ((done.h as f64 * sy) as i64).clamp(0, MAX_COORD_EMU);
                                done.body.inset_l = ((done.body.inset_l as f64 * sx) as i64)
                                    .clamp(0, MAX_COORD_EMU);
                                done.body.inset_r = ((done.body.inset_r as f64 * sx) as i64)
                                    .clamp(0, MAX_COORD_EMU);
                                done.body.inset_t = ((done.body.inset_t as f64 * sy) as i64)
                                    .clamp(0, MAX_COORD_EMU);
                                done.body.inset_b = ((done.body.inset_b as f64 * sy) as i64)
                                    .clamp(0, MAX_COORD_EMU);
                                let font_factor = sy.clamp(0.05, 20.0);
                                for para in done.paragraphs.iter_mut() {
                                    for run in para.runs.iter_mut() {
                                        if let Some(size) = run.font_size {
                                            run.font_size =
                                                Some((size * font_factor).clamp(1.0, MAX_FONT_PT));
                                        }
                                    }
                                }
                            }
                            if shapes.len() < MAX_SHAPES_PER_SLIDE {
                                shapes.push(done);
                            } else {
                                issues.truncated = true;
                            }
                        }
                    }
                    b"bodyPr" => in_body_pr = in_body_pr.saturating_sub(1),
                    b"lstStyle" => {
                        in_lst_style = in_lst_style.saturating_sub(1);
                        lst_level = None;
                    }
                    b"rPr" | b"defRPr" | b"endParaRPr" => rpr_target = None,
                    b"lnSpc" | b"spcBef" | b"spcAft" => spacing_target = None,
                    _ if in_lst_style > 0
                        && local.len() == 7
                        && local.starts_with(b"lvl")
                        && local.ends_with(b"pPr") =>
                    {
                        lst_level = None;
                    }
                    b"bg" => in_bg = in_bg.saturating_sub(1),
                    b"ln" => {
                        if in_ln_depth == Some(depth) {
                            in_ln_depth = None;
                        }
                    }
                    b"solidFill" => {
                        if bg_fill_depth == Some(depth) {
                            bg_fill_depth = None;
                        }
                        if fill_depth == Some(depth) {
                            fill_depth = None;
                        }
                    }
                    b"txBody" => in_txbody = in_txbody.saturating_sub(1),
                    b"tbl" => in_table = in_table.saturating_sub(1),
                    b"tr" if in_table > 0 => {
                        if let Some(top) = stack.last_mut() {
                            if top.table_rows.len() < MAX_TABLE_ROWS_PER_SHAPE {
                                top.table_rows.push(std::mem::take(&mut cur_row));
                            } else {
                                cur_row.clear();
                                issues.truncated = true;
                            }
                        }
                    }
                    b"tc" if in_table > 0 => {
                        if let Some(cell) = cur_cell.take() {
                            if cur_row.len() < MAX_TABLE_COLS {
                                cur_row.push(cell.trim().to_string());
                            } else {
                                issues.truncated = true;
                            }
                        }
                    }
                    b"t" => in_run_text = false,
                    b"r" if in_txbody > 0 => {
                        if let (Some(mut run), Some(para)) = (cur_run.take(), cur_para.as_mut()) {
                            // Inherit from pPr/defRPr, then lstStyle
                            // level defaults (then level 0).
                            inherit_run(
                                &mut run,
                                &cur_para_def.run.clone(),
                                cur_run_bold_set,
                                cur_run_italic_set,
                                cur_run_underline_set,
                            );
                            if let Some(top) = stack.last() {
                                for level in [para.level, 0] {
                                    if let Some(d) = top.lst_defaults.get(&level) {
                                        inherit_run(
                                            &mut run,
                                            &d.run,
                                            cur_run_bold_set,
                                            cur_run_italic_set,
                                            cur_run_underline_set,
                                        );
                                    }
                                }
                            }
                            if !run.text.is_empty() {
                                if para.runs.len() < MAX_RUNS_PER_PARAGRAPH {
                                    para.runs.push(run);
                                } else if let Some(last) = para.runs.last_mut() {
                                    // Keep the text, drop the extra styling.
                                    if last.text.len() + run.text.len() <= MAX_RUN_CHARS {
                                        last.text.push_str(&run.text);
                                    } else {
                                        issues.truncated = true;
                                    }
                                }
                            }
                        }
                    }
                    b"p" if in_txbody > 0 && in_lst_style == 0 => {
                        if let Some(mut para) = cur_para.take() {
                            let lst = stack.last().and_then(|top| {
                                top.lst_defaults
                                    .get(&para.level)
                                    .or_else(|| top.lst_defaults.get(&0))
                                    .cloned()
                            });
                            if para.align.is_none() {
                                para.align = lst.as_ref().and_then(|d| d.align.clone());
                            }
                            para.space_before_pt = cur_para_def
                                .space_before_pt
                                .or_else(|| lst.as_ref().and_then(|d| d.space_before_pt));
                            para.space_after_pt = cur_para_def
                                .space_after_pt
                                .or_else(|| lst.as_ref().and_then(|d| d.space_after_pt));
                            let max_font = para
                                .runs
                                .iter()
                                .filter_map(|r| r.font_size)
                                .fold(18.0f64, f64::max);
                            let mut line_spacing = cur_para_def
                                .line_spacing
                                .or_else(|| cur_para_def.line_spacing_pt.map(|pt| pt / max_font))
                                .or_else(|| lst.as_ref().and_then(|d| d.line_spacing))
                                .or_else(|| {
                                    lst.as_ref()
                                        .and_then(|d| d.line_spacing_pt)
                                        .map(|pt| pt / max_font)
                                });
                            if let Some(top) = stack.last() {
                                if top.body.ln_spc_reduction > 0.0 {
                                    let base = line_spacing.unwrap_or(1.0);
                                    line_spacing = Some(base * (1.0 - top.body.ln_spc_reduction));
                                }
                            }
                            para.line_spacing = line_spacing.map(|v| v.clamp(0.5, 3.0));
                            // endParaRPr fills whatever is still missing.
                            for run in para.runs.iter_mut() {
                                inherit_run(run, &cur_end_para, true, true, true);
                            }
                            if in_table == 0 {
                                if let Some(top) = stack.last_mut() {
                                    if top.paragraphs.len() < MAX_PARAGRAPHS_PER_SHAPE {
                                        top.paragraphs.push(para);
                                    } else {
                                        issues.truncated = true;
                                    }
                                }
                            }
                        }
                    }
                    _ => {}
                }
                depth = depth.saturating_sub(1);
            }
            Ok(Event::Eof) => {
                if !stack.is_empty() || alt_content_depth > 0 || skip_fallback_depth.is_some() {
                    issues.malformed = true; // truncated part
                }
                break;
            }
            Err(_) => {
                issues.malformed = true;
                break;
            }
            _ => {}
        }
    }
    (shapes, slide_bg_color, issues)
}

/// Speaker-notes plain text from a notesSlide part.
/// Returns (text, issues); AlternateContent Fallback is skipped here too
/// so notes do not duplicate, and <a:br/> becomes a line break.
fn parse_notes_text(xml: &[u8]) -> (Option<String>, ParseIssues) {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut lines: Vec<String> = Vec::new();
    let mut cur = String::new();
    let mut in_text = false;
    let mut in_para = false;
    let mut issues = ParseIssues::default();
    let mut total_chars = 0usize;
    let mut depth = 0usize;
    let mut alt_content_depth = 0usize;
    let mut skip_fallback_depth: Option<usize> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                depth += 1;
                if skip_fallback_depth.is_some() {
                    continue;
                }
                if local_is(&e.name(), b"Fallback") && alt_content_depth > 0 {
                    skip_fallback_depth = Some(depth);
                } else if local_is(&e.name(), b"AlternateContent") {
                    alt_content_depth += 1;
                } else if local_is(&e.name(), b"p") {
                    in_para = true;
                    cur.clear();
                } else if local_is(&e.name(), b"t") {
                    in_text = true;
                } else if local_is(&e.name(), b"br") && in_para {
                    cur.push('\n');
                }
            }
            Ok(Event::Empty(e)) => {
                if skip_fallback_depth.is_none() && local_is(&e.name(), b"br") && in_para {
                    cur.push('\n');
                }
            }
            Ok(Event::Text(t)) => {
                if skip_fallback_depth.is_none() && in_text && in_para {
                    match t.unescape() {
                        Ok(text) => {
                            if cur.len() + text.len() <= MAX_NOTES_CHARS {
                                cur.push_str(&text);
                            } else {
                                issues.truncated = true;
                            }
                        }
                        Err(_) => issues.malformed = true,
                    }
                }
            }
            Ok(Event::End(e)) => {
                if let Some(skip_depth) = skip_fallback_depth {
                    if depth == skip_depth && local_is(&e.name(), b"Fallback") {
                        skip_fallback_depth = None;
                    }
                    depth = depth.saturating_sub(1);
                    continue;
                }
                if local_is(&e.name(), b"AlternateContent") {
                    alt_content_depth = alt_content_depth.saturating_sub(1);
                } else if local_is(&e.name(), b"t") {
                    in_text = false;
                } else if local_is(&e.name(), b"p") {
                    in_para = false;
                    let line = cur.trim().to_string();
                    // Skip the slide-number placeholder line.
                    if !line.is_empty() && line.parse::<u32>().is_err() && !line.starts_with('<') {
                        if lines.len() < MAX_NOTES_LINES
                            && total_chars + line.len() <= MAX_NOTES_CHARS
                        {
                            total_chars += line.len();
                            lines.push(line);
                        } else {
                            issues.truncated = true;
                        }
                    }
                }
                depth = depth.saturating_sub(1);
            }
            Ok(Event::Eof) => break,
            Err(_) => {
                issues.malformed = true;
                break;
            }
            _ => {}
        }
    }
    let text = if lines.is_empty() {
        None
    } else {
        Some(lines.join("\n"))
    };
    (text, issues)
}

pub(crate) fn image_mime(part: &str) -> Option<&'static str> {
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

/// Pixel dimensions from an image header (PNG/JPEG/GIF/BMP/WebP), also
/// verifying the magic bytes match the declared MIME type so a renamed
/// SVG/other payload cannot ride in under a raster extension. None when
/// the header is malformed, mismatched, or (JPEG) the SOF marker lies
/// beyond the scanned prefix.
pub(crate) fn image_dimensions(bytes: &[u8], mime: &str) -> Option<(u32, u32)> {
    fn be16(b: &[u8], i: usize) -> Option<u32> {
        Some(u16::from_be_bytes([*b.get(i)?, *b.get(i + 1)?]) as u32)
    }
    fn be32(b: &[u8], i: usize) -> Option<u32> {
        Some(u32::from_be_bytes([
            *b.get(i)?,
            *b.get(i + 1)?,
            *b.get(i + 2)?,
            *b.get(i + 3)?,
        ]))
    }
    fn le16(b: &[u8], i: usize) -> Option<u32> {
        Some(u16::from_le_bytes([*b.get(i)?, *b.get(i + 1)?]) as u32)
    }
    fn le32(b: &[u8], i: usize) -> Option<u32> {
        Some(u32::from_le_bytes([
            *b.get(i)?,
            *b.get(i + 1)?,
            *b.get(i + 2)?,
            *b.get(i + 3)?,
        ]))
    }
    let dims = match mime {
        "image/png" => {
            if !bytes.starts_with(&[0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
                || bytes.get(12..16) != Some(b"IHDR".as_slice())
            {
                return None;
            }
            (be32(bytes, 16)?, be32(bytes, 20)?)
        }
        "image/gif" => {
            if !(bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a")) {
                return None;
            }
            (le16(bytes, 6)?, le16(bytes, 8)?)
        }
        "image/bmp" => {
            if !bytes.starts_with(b"BM") {
                return None;
            }
            let dib = le32(bytes, 14)?;
            if dib >= 40 {
                let w = le32(bytes, 18)? as i32;
                let h = le32(bytes, 22)? as i32;
                if w <= 0 || h == 0 {
                    return None;
                }
                (w as u32, h.unsigned_abs())
            } else if dib == 12 {
                (le16(bytes, 18)?, le16(bytes, 20)?)
            } else {
                return None;
            }
        }
        "image/webp" => {
            if bytes.get(0..4) != Some(b"RIFF".as_slice())
                || bytes.get(8..12) != Some(b"WEBP".as_slice())
            {
                return None;
            }
            match bytes.get(12..16) {
                Some(b"VP8X") => {
                    // Canvas size minus one, 24-bit little-endian each.
                    let le24 = |i: usize| -> Option<u32> {
                        Some(
                            *bytes.get(i)? as u32
                                | ((*bytes.get(i + 1)? as u32) << 8)
                                | ((*bytes.get(i + 2)? as u32) << 16),
                        )
                    };
                    (le24(24)? + 1, le24(27)? + 1)
                }
                Some(b"VP8L") => {
                    if bytes.get(20) != Some(&0x2F) {
                        return None;
                    }
                    let b21 = *bytes.get(21)? as u32;
                    let b22 = *bytes.get(22)? as u32;
                    let b23 = *bytes.get(23)? as u32;
                    let b24 = *bytes.get(24)? as u32;
                    let w = (b21 | ((b22 & 0x3F) << 8)) + 1;
                    let h = ((b22 >> 6) | (b23 << 2) | ((b24 & 0x0F) << 10)) + 1;
                    (w, h)
                }
                Some(b"VP8 ") => {
                    if bytes.get(23..26) != Some([0x9D, 0x01, 0x2A].as_slice()) {
                        return None;
                    }
                    (le16(bytes, 26)? & 0x3FFF, le16(bytes, 28)? & 0x3FFF)
                }
                _ => return None,
            }
        }
        "image/jpeg" => {
            if !bytes.starts_with(&[0xFF, 0xD8]) {
                return None;
            }
            let mut i = 2usize;
            loop {
                // Find the next marker: 0xFF, padding 0xFFs, marker byte.
                if bytes.get(i) != Some(&0xFF) {
                    return None;
                }
                while bytes.get(i) == Some(&0xFF) {
                    i += 1;
                }
                let marker = *bytes.get(i)?;
                i += 1;
                match marker {
                    // Standalone markers carry no length (TEM, RSTn, SOI).
                    0x01 | 0xD0..=0xD8 => continue,
                    // EOI / SOS: image data started without a frame header.
                    0xD9 | 0xDA => return None,
                    // SOF0..SOF15 except DHT/JPG/DAC.
                    0xC0..=0xCF if !matches!(marker, 0xC4 | 0xC8 | 0xCC) => {
                        let h = be16(bytes, i + 3)?;
                        let w = be16(bytes, i + 5)?;
                        break (w, h);
                    }
                    _ => {
                        let len = be16(bytes, i)? as usize;
                        if len < 2 {
                            return None;
                        }
                        i += len;
                    }
                }
            }
        }
        _ => return None,
    };
    if dims.0 == 0 || dims.1 == 0 {
        None
    } else {
        Some(dims)
    }
}

/// Whether an image's declared (zip-entry) size fits the single-image
/// cap and the remaining deck budget. Checked before decompressing so
/// an over-budget image is never inflated just to be thrown away.
fn image_size_fits(declared_bytes: u64, remaining_budget: u64) -> bool {
    declared_bytes <= MAX_IMAGE_BYTES && declared_bytes <= remaining_budget
}

pub(crate) fn image_pixels_fit(width: u32, height: u32, pixels_used_total: u64) -> bool {
    let pixels = width as u64 * height as u64;
    width <= MAX_IMAGE_DIMENSION
        && height <= MAX_IMAGE_DIMENSION
        && pixels <= MAX_IMAGE_PIXELS
        && pixels_used_total.saturating_add(pixels) <= MAX_IMAGE_PIXELS_TOTAL
}

/// Default placement (slide fractions) for a shape with no xfrm of its
/// own — typically a layout placeholder. Titles go to the top band,
/// subtitles under them, everything else shares the remaining area in
/// equal horizontal bands (slot of count) so several placeholders do
/// not all stack full-screen on top of each other.
fn default_placeholder_layout(
    placeholder_type: Option<&str>,
    slot: usize,
    count: usize,
) -> (f64, f64, f64, f64) {
    match placeholder_type {
        Some("title") | Some("ctrTitle") => (0.05, 0.04, 0.90, 0.18),
        Some("subTitle") => (0.10, 0.26, 0.80, 0.16),
        _ => {
            let count = count.max(1);
            let slot = slot.min(count - 1);
            if count == 1 {
                (0.05, 0.08, 0.90, 0.84)
            } else {
                let band = 0.70 / count as f64;
                (
                    0.05,
                    0.24 + slot as f64 * band,
                    0.90,
                    (band - 0.02).max(0.05),
                )
            }
        }
    }
}

fn is_title_like(placeholder_type: Option<&str>) -> bool {
    matches!(
        placeholder_type,
        Some("title") | Some("ctrTitle") | Some("subTitle")
    )
}

/// Slide-fraction geometry for a shape with a transform, clamped so a
/// crafted deck cannot produce absurd percentages. Partially off-slide
/// shapes (bleed backgrounds) keep working within the clamp range.
fn shape_fractions(b: &ShapeBuilder, slide_w: i64, slide_h: i64) -> (f64, f64, f64, f64) {
    (
        (b.x as f64 / slide_w as f64).clamp(-1.0, 2.0),
        (b.y as f64 / slide_h as f64).clamp(-1.0, 2.0),
        (b.w as f64 / slide_w as f64).clamp(0.0, 3.0),
        (b.h as f64 / slide_h as f64).clamp(0.0, 3.0),
    )
}

/// Rough advance width of one character in ems. CJK glyphs are a full
/// em in the fonts these decks use; Latin averages well under half.
fn char_width_em(c: char) -> f64 {
    match c {
        ' ' => 0.28,
        '\t' => 1.0,
        c if ('\u{1100}'..='\u{11FF}').contains(&c)
            || ('\u{2E80}'..='\u{A4CF}').contains(&c)
            || ('\u{AC00}'..='\u{D7A3}').contains(&c)
            || ('\u{F900}'..='\u{FAFF}').contains(&c)
            || ('\u{FE30}'..='\u{FE6F}').contains(&c)
            || ('\u{FF00}'..='\u{FF60}').contains(&c)
            || ('\u{20000}'..='\u{2FA1F}').contains(&c) =>
        {
            1.0
        }
        'i' | 'I' | 'l' | 'j' | '.' | ',' | ':' | ';' | '\'' | '!' | '|' => 0.28,
        'm' | 'w' | 'M' | 'W' => 0.85,
        c if c.is_ascii_uppercase() => 0.68,
        c if c.is_ascii_digit() => 0.55,
        c if c.is_ascii() => 0.5,
        _ => 0.6,
    }
}

/// Apply the frame's normAutofit fontScale, fill theme-default fonts,
/// and — for frames that must not wrap (wrap="none") or were autofit
/// by PowerPoint — shrink a single-line paragraph whose estimated
/// width still exceeds the visible box. The estimate guards the
/// cases fontScale alone cannot: missing/stale autofit data, a box
/// wider than the slide (centered text then clips at both slide
/// edges), and local font metrics wider than the author's.
#[allow(clippy::too_many_arguments)]
fn apply_text_fit(
    paragraphs: &mut [PptParagraph],
    body: &BodyProps,
    x: f64,
    w: f64,
    slide_w_emu: i64,
    theme: &ThemeFonts,
) {
    let slide_w_pt = slide_w_emu as f64 / 12_700.0;
    for para in paragraphs.iter_mut() {
        for run in para.runs.iter_mut() {
            if run.latin_font.is_none() && run.east_asian_font.is_none() {
                run.latin_font = theme.minor_latin.clone();
                run.east_asian_font = theme.minor_ea.clone();
            }
            if body.norm_autofit && body.font_scale < 1.0 {
                let base = run.font_size.unwrap_or(18.0);
                run.font_size = Some((base * body.font_scale).clamp(1.0, MAX_FONT_PT));
            }
        }
        if !(body.wrap_none || body.norm_autofit) {
            continue;
        }
        if para.runs.iter().any(|r| r.text.contains('\n')) {
            continue;
        }
        let insets_pt = (body.inset_l + body.inset_r) as f64 / 12_700.0;
        let inner_pt = w * slide_w_pt - insets_pt;
        // Width actually visible on the slide for this alignment: a
        // centered box wider than the slide clips symmetrically.
        let visible_pt = match para.align.as_deref() {
            Some("center") => {
                let cx = x + w / 2.0;
                2.0 * cx.min(1.0 - cx) * slide_w_pt - insets_pt
            }
            Some("right") => (x + w) * slide_w_pt - body.inset_r as f64 / 12_700.0,
            _ => (1.0 - x) * slide_w_pt - body.inset_l as f64 / 12_700.0,
        };
        let avail_pt = inner_pt.min(visible_pt);
        if avail_pt < 10.0 {
            continue;
        }
        let est_pt: f64 = para
            .runs
            .iter()
            .map(|run| {
                let size = run.font_size.unwrap_or(18.0);
                run.text.chars().map(char_width_em).sum::<f64>() * size
            })
            .sum();
        if est_pt > avail_pt {
            let factor = (avail_pt / est_pt).clamp(0.3, 1.0);
            for run in para.runs.iter_mut() {
                let base = run.font_size.unwrap_or(18.0);
                run.font_size = Some((base * factor).clamp(1.0, MAX_FONT_PT));
            }
        }
    }
}

pub(crate) fn load_pptx(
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
    // Declared (and by validate_zip_package, verified) uncompressed size
    // per entry, for pre-checking images before decompressing them.
    let entry_sizes: HashMap<&str, u64> =
        entries.iter().map(|e| (e.name.as_str(), e.size)).collect();
    if !names.iter().any(|n| n == "[Content_Types].xml")
        || !names.iter().any(|n| n == "ppt/presentation.xml")
    {
        return Err("该文件不是有效的 .pptx 演示文稿（缺少必需部件）".to_string());
    }

    let file = File::open(pptx_path).map_err(|e| format!("打开 .pptx 文件失败: {}", e))?;
    let mut archive =
        ZipArchive::new(file).map_err(|e| format!("无效的 .pptx 压缩包结构: {}", e))?;

    let (slide_w, slide_h, slide_parts, presentation_warnings) = parse_presentation(&mut archive)?;

    // Theme fonts resolve +mj-ea/+mn-lt tokens and default run fonts.
    // Most decks carry exactly one theme part; take the first sorted.
    let theme = {
        let mut theme_parts: Vec<&String> = names
            .iter()
            .filter(|n| n.starts_with("ppt/theme/") && n.ends_with(".xml"))
            .collect();
        theme_parts.sort();
        match theme_parts.first() {
            Some(part) => read_entry(&mut archive, part, MAX_XML_BYTES)?
                .map(|xml| parse_theme_fonts(&xml))
                .unwrap_or_default(),
            None => ThemeFonts::default(),
        }
    };

    let mut warnings = extra_warnings;
    warnings.extend(presentation_warnings);
    let is_liteoffice_native = read_entry(&mut archive, "docProps/app.xml", MAX_XML_BYTES)
        .ok()
        .flatten()
        .map(|bytes| {
            let text = String::from_utf8_lossy(&bytes);
            text.contains("<Application>LiteOffice</Application>")
        })
        .unwrap_or(false);
    let has_advanced_parts = names.iter().any(|n| {
        let lower = n.to_ascii_lowercase();
        lower.starts_with("ppt/charts/")
            || lower.starts_with("ppt/diagrams/")
            || lower.starts_with("ppt/activex/")
            || lower.starts_with("ppt/embeddings/")
            || lower.contains("vbaproject")
            || (lower.starts_with("ppt/media/") && image_mime(n).is_none())
    });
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
    let mut image_pixels_total: u64 = 0;
    // target part -> data URI (None = known-skipped). The same image
    // referenced from many slides is decompressed/encoded/budgeted once.
    let mut image_cache: HashMap<String, (Option<String>, bool)> = HashMap::new();
    let mut skipped_images = 0usize;
    let mut pixel_skipped_images = 0usize;
    let mut malformed_parts = 0usize;
    let mut truncated_content = false;
    let mut placeholder_defaulted = 0usize;
    let mut any_timing_or_transition = false;
    let mut shapes_total = 0usize;
    let mut paragraphs_total = 0usize;
    let mut text_bytes_total = 0usize;
    let mut table_cells_total = 0usize;
    let mut image_shapes_total = 0usize;
    let mut slide_xml_bytes_total: u64 = 0;
    let mut slides_truncated_by_xml_cap = false;

    for part in slide_parts.iter().take(MAX_SLIDES) {
        let Some(xml) = read_entry(&mut archive, part, MAX_XML_BYTES)? else {
            warnings.push(format!("幻灯片部件 {} 缺失，已跳过。", part));
            continue;
        };
        slide_xml_bytes_total = slide_xml_bytes_total.saturating_add(xml.len() as u64);
        if slide_xml_bytes_total > MAX_SLIDE_XML_BYTES_TOTAL {
            slides_truncated_by_xml_cap = true;
            break;
        }
        // Slide rels live next to the part: ppt/slides/_rels/slide1.xml.rels
        let (dir, file_name) = match part.rsplit_once('/') {
            Some((d, f)) => (d.to_string(), f.to_string()),
            None => (String::new(), part.clone()),
        };
        let rels_name = format!("{}/_rels/{}.rels", dir, file_name);
        let rels = match read_entry(&mut archive, &rels_name, MAX_XML_BYTES)? {
            Some(bytes) => {
                slide_xml_bytes_total = slide_xml_bytes_total.saturating_add(bytes.len() as u64);
                let (rels, malformed) = parse_rels(&bytes, part);
                if malformed {
                    malformed_parts += 1;
                }
                rels
            }
            None => HashMap::new(),
        };

        let (builders, slide_bg_color, issues) = parse_slide_xml(&xml, &theme);
        if issues.malformed {
            malformed_parts += 1;
        }
        truncated_content |= issues.truncated;
        any_timing_or_transition |= issues.has_timing_or_transition;

        // Count renderable shapes without their own transform up front so
        // default placeholder bands can share the slide instead of all
        // stacking full-screen.
        let missing_layout = |b: &ShapeBuilder| {
            (!b.has_xfrm || b.w <= 0 || b.h <= 0)
                && (b
                    .paragraphs
                    .iter()
                    .any(|p| p.runs.iter().any(|r| !r.text.trim().is_empty()))
                    || !b.table_rows.is_empty()
                    || b.image_rid.is_some()
                    || b.fill_color.is_some()
                    || b.border_color.is_some())
        };
        let missing_body_count = builders
            .iter()
            .filter(|b| missing_layout(b) && !is_title_like(b.placeholder_type.as_deref()))
            .count();
        let mut missing_body_slot = 0usize;

        let mut shapes: Vec<PptShape> = Vec::new();
        for mut b in builders {
            if shapes_total >= MAX_SHAPES_TOTAL {
                truncated_content = true;
                break;
            }
            // Deck-wide paragraph / text budgets: trim this shape to what
            // remains rather than dropping the whole slide.
            if paragraphs_total + b.paragraphs.len() > MAX_PARAGRAPHS_TOTAL {
                let keep = MAX_PARAGRAPHS_TOTAL.saturating_sub(paragraphs_total);
                b.paragraphs.truncate(keep);
                truncated_content = true;
            }
            for para in b.paragraphs.iter_mut() {
                for run in para.runs.iter_mut() {
                    if text_bytes_total + run.text.len() > MAX_TEXT_BYTES_TOTAL {
                        let keep = MAX_TEXT_BYTES_TOTAL.saturating_sub(text_bytes_total);
                        let mut cut = keep.min(run.text.len());
                        while cut > 0 && !run.text.is_char_boundary(cut) {
                            cut -= 1;
                        }
                        run.text.truncate(cut);
                        truncated_content = true;
                    }
                    text_bytes_total += run.text.len();
                }
            }
            paragraphs_total += b.paragraphs.len();
            // Deck-wide table cell budget.
            let mut cells_here: usize = b.table_rows.iter().map(|r| r.len()).sum();
            while table_cells_total + cells_here > MAX_TABLE_CELLS_TOTAL {
                match b.table_rows.pop() {
                    Some(row) => {
                        cells_here -= row.len();
                        truncated_content = true;
                    }
                    None => break,
                }
            }
            table_cells_total += cells_here;

            let has_text = b
                .paragraphs
                .iter()
                .any(|p| p.runs.iter().any(|r| !r.text.trim().is_empty()));
            let is_table = !b.table_rows.is_empty();
            let mut image_data_uri: Option<String> = None;
            if let Some(rid) = &b.image_rid {
                if image_shapes_total >= MAX_IMAGE_SHAPES_TOTAL {
                    skipped_images += 1;
                    truncated_content = true;
                } else if let Some(target) = rels.get(rid) {
                    match image_mime(target) {
                        Some(mime) => {
                            if let Some((cached, was_pixel_skip)) = image_cache.get(target) {
                                image_data_uri = cached.clone();
                                if image_data_uri.is_none() {
                                    skipped_images += 1;
                                    if *was_pixel_skip {
                                        pixel_skipped_images += 1;
                                    }
                                }
                            } else {
                                let mut pixel_skip = false;
                                // Pre-check the declared entry size before
                                // decompressing anything.
                                let declared = entry_sizes.get(target.as_str()).copied();
                                let uri = match declared {
                                    Some(size) if image_size_fits(size, image_budget) => {
                                        // Read only the header first and
                                        // reject absurd pixel dimensions
                                        // before inflating/encoding the
                                        // whole image for the webview.
                                        let header = match archive.by_name(target) {
                                            Ok(mut entry) => {
                                                let mut buf = Vec::new();
                                                entry
                                                    .by_ref()
                                                    .take(IMAGE_HEADER_SCAN_BYTES)
                                                    .read_to_end(&mut buf)
                                                    .ok()
                                                    .map(|_| buf)
                                            }
                                            Err(_) => None,
                                        };
                                        match header.and_then(|h| image_dimensions(&h, mime)) {
                                            Some((w, h))
                                                if image_pixels_fit(w, h, image_pixels_total) =>
                                            {
                                                match read_entry(
                                                    &mut archive,
                                                    target,
                                                    MAX_IMAGE_BYTES,
                                                ) {
                                                    Ok(Some(bytes))
                                                        if (bytes.len() as u64) <= image_budget =>
                                                    {
                                                        image_budget -= bytes.len() as u64;
                                                        image_pixels_total += w as u64 * h as u64;
                                                        Some(format!(
                                                            "data:{};base64,{}",
                                                            mime,
                                                            BASE64.encode(&bytes)
                                                        ))
                                                    }
                                                    _ => {
                                                        skipped_images += 1;
                                                        None
                                                    }
                                                }
                                            }
                                            Some(_) => {
                                                pixel_skip = true;
                                                pixel_skipped_images += 1;
                                                skipped_images += 1;
                                                None
                                            }
                                            None => {
                                                skipped_images += 1;
                                                None
                                            }
                                        }
                                    }
                                    _ => {
                                        skipped_images += 1;
                                        None
                                    }
                                };
                                image_cache.insert(target.clone(), (uri.clone(), pixel_skip));
                                image_data_uri = uri;
                            }
                        }
                        None => skipped_images += 1,
                    }
                } else {
                    skipped_images += 1;
                }
                if image_data_uri.is_some() {
                    image_shapes_total += 1;
                }
            }
            if !has_text
                && !is_table
                && image_data_uri.is_none()
                && b.fill_color.is_none()
                && b.border_color.is_none()
            {
                continue; // empty placeholder / decorative shape without fill or border
            }
            let kind = if is_table {
                "table"
            } else if image_data_uri.is_some() && !has_text {
                "image"
            } else {
                "text"
            };
            // Fractions of slide size; shapes without a transform (layout
            // placeholders) get a default band by placeholder type.
            let (x, y, w, h) = if b.has_xfrm && b.w > 0 && b.h > 0 {
                shape_fractions(&b, slide_w, slide_h)
            } else {
                placeholder_defaulted += 1;
                if is_title_like(b.placeholder_type.as_deref()) {
                    default_placeholder_layout(b.placeholder_type.as_deref(), 0, 1)
                } else {
                    let slot = missing_body_slot;
                    missing_body_slot += 1;
                    default_placeholder_layout(
                        b.placeholder_type.as_deref(),
                        slot,
                        missing_body_count,
                    )
                }
            };
            apply_text_fit(&mut b.paragraphs, &b.body, x, w, slide_w, &theme);
            shapes_total += 1;
            let border_width_pt = if b.border_color.is_some() {
                b.border_width_pt.or(Some(1.0))
            } else {
                None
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
                border_color: b.border_color,
                border_width_pt,
                shape_preset: b.shape_preset,
                wrap_none: b.body.wrap_none,
                anchor: b.body.anchor.clone(),
                inset_l: (b.body.inset_l as f64 / slide_w as f64).clamp(0.0, 0.25),
                inset_t: (b.body.inset_t as f64 / slide_h as f64).clamp(0.0, 0.25),
                inset_r: (b.body.inset_r as f64 / slide_w as f64).clamp(0.0, 0.25),
                inset_b: (b.body.inset_b as f64 / slide_h as f64).clamp(0.0, 0.25),
            });
        }

        // Speaker notes via the slide's notesSlide relationship.
        let mut notes = None;
        for target in rels.values() {
            if target.contains("notesSlides/") {
                if let Ok(Some(bytes)) = read_entry(&mut archive, target, MAX_XML_BYTES) {
                    slide_xml_bytes_total =
                        slide_xml_bytes_total.saturating_add(bytes.len() as u64);
                    let (text, issues) = parse_notes_text(&bytes);
                    if issues.malformed {
                        malformed_parts += 1;
                    }
                    truncated_content |= issues.truncated;
                    notes = text;
                }
                break;
            }
        }

        slides.push(PptSlide {
            shapes,
            notes,
            background_color: slide_bg_color,
        });
    }

    if total_slides > MAX_SLIDES || slides_truncated_by_xml_cap {
        warnings.push(format!(
            "该演示文稿共 {} 页，仅加载前 {} 页。",
            total_slides,
            slides.len()
        ));
    }
    if malformed_parts > 0 {
        warnings.push(format!(
            "有 {} 个幻灯片部件 XML 损坏或截断，相关内容可能不完整。",
            malformed_parts
        ));
    }
    if truncated_content {
        warnings.push("该演示文稿内容过多（形状/文字/表格超过上限），已截断超出部分。".to_string());
    }
    if placeholder_defaulted > 0 {
        warnings.push(format!(
            "有 {} 个占位符缺少位置信息，已按默认布局排布，位置可能与原稿不同。",
            placeholder_defaulted
        ));
    }
    if pixel_skipped_images > 0 {
        warnings.push(format!(
            "有 {} 张图片像素尺寸过大（超过 {}×{} 或总像素上限）未显示。",
            pixel_skipped_images, MAX_IMAGE_DIMENSION, MAX_IMAGE_DIMENSION
        ));
    }
    let other_skipped = skipped_images.saturating_sub(pixel_skipped_images);
    if other_skipped > 0 {
        warnings.push(format!(
            "有 {} 张图片因格式不支持或超过大小上限未显示。",
            other_skipped
        ));
    }
    if slides.is_empty() {
        return Err("该 .pptx 没有可读取的幻灯片".to_string());
    }

    let load_truncated = total_slides > MAX_SLIDES
        || slides_truncated_by_xml_cap
        || truncated_content
        || skipped_images > 0;
    let has_unsupported_features = !is_liteoffice_native
        || has_advanced_parts
        || any_timing_or_transition
        || placeholder_defaulted > 0;
    let final_notice = match notice {
        Some(n) => Some(n),
        None if source_format == "pptx" && (!is_liteoffice_native || load_truncated) => Some(
            "已按查看模式打开演示文稿；支持全屏放映与编辑（编辑后保存默认建议另存为，以保留原稿的母版/动画等高级特性）。"
                .to_string(),
        ),
        None => None,
    };

    Ok(PptDocumentData {
        path: Some(display_path.to_string_lossy().into_owned()),
        file_name: extract_file_name(display_path),
        source_format: source_format.to_string(),
        mode: mode.to_string(),
        notice: final_notice,
        slide_width_emu: slide_w,
        slide_height_emu: slide_h,
        slides,
        file_modified_ms: file_modified_ms(display_path),
        warnings,
        is_liteoffice_native,
        has_unsupported_features,
        load_truncated,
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

/// PowerShell that converts .ppt -> .pptx via PowerPoint/WPS COM with
/// macros force-disabled. Exit codes: 0 converted, 2 no engine could be
/// created (not installed), 3 an engine is installed but already running.
///
/// An already-running instance is never borrowed: driving it would flip
/// AutomationSecurity/display settings in the user's session, and
/// Quit()-ing it would close their documents. Only an instance this
/// script created itself (verified by a new POWERPNT/wpp process
/// appearing) is Quit. The process check also covers the race where
/// the user starts PowerPoint between the GetActiveObject probe and
/// New-Object, which would otherwise attach to their fresh instance.
#[cfg_attr(not(target_os = "windows"), allow(dead_code))]
fn ppt_com_script(src: &str, dst: &str) -> String {
    let src = src.replace('\'', "''");
    let dst = dst.replace('\'', "''");
    // PpSaveAsFileType 24 = ppSaveAsOpenXMLPresentation (.pptx).
    format!(
        "$ErrorActionPreference='Stop'; \
$app=$null; $own_app=$false; $saw_running=$false; \
$proc_names=@('POWERPNT','wpp'); \
$before=@(Get-Process -Name $proc_names -ErrorAction SilentlyContinue | ForEach-Object {{ $_.Id }}); \
foreach($prog_id in @('PowerPoint.Application','KWPP.Application','Wpp.Application')) {{ \
try {{ $existing = [System.Runtime.InteropServices.Marshal]::GetActiveObject($prog_id); \
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($existing); $saw_running=$true; continue }} catch {{}} \
try {{ $candidate = New-Object -ComObject $prog_id }} catch {{ continue }} \
$after=@(Get-Process -Name $proc_names -ErrorAction SilentlyContinue | ForEach-Object {{ $_.Id }}); \
$new_pids=@($after | Where-Object {{ $before -notcontains $_ }}); \
if ($new_pids.Count -eq 0 -and $after.Count -gt 0) {{ \
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($candidate); $saw_running=$true; continue }} \
$app=$candidate; $own_app=$true; break \
}} \
if ($null -eq $app) {{ if ($saw_running) {{ exit 3 }} else {{ exit 2 }} }} \
try {{ \
try {{ $app.Visible = $false }} catch {{}} \
try {{ $app.AutomationSecurity = 3 }} catch {{}} \
try {{ $app.DisplayAlerts = 1 }} catch {{}} \
$pres = $app.Presentations.Open('{src}', $true, $false, $false); \
try {{ $pres.SaveAs('{dst}', 24) }} finally {{ $pres.Close() }} \
}} finally {{ \
if ($own_app) {{ try {{ $app.Quit() }} catch {{}} }} \
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) \
}}",
        src = src,
        dst = dst
    )
}

/// Remove the private temp directory holding a converted .pptx (which
/// contains a full copy of the original deck). Only directories this
/// module created (liteoffice-ppt*) are removed.
fn remove_converted_dir(converted_path: &Path) {
    if let Some(parent) = converted_path.parent() {
        let ours = parent
            .file_name()
            .and_then(|n| n.to_str())
            .map(|n| n.starts_with("liteoffice-ppt"))
            .unwrap_or(false);
        if ours {
            let _ = fs::remove_dir_all(parent);
        }
    }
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
                notes.push(format!("LibreOffice 转换失败（退出码 {:?}）", output.code));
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
            let ps = ppt_com_script(&ppt_path.to_string_lossy(), &out_file.to_string_lossy());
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
                    notes.push(match output.code {
                        // Installed but already running: not "no engine".
                        Some(3) => "PowerPoint/WPS 正在运行，为避免影响正在编辑的文档，未借用该实例转换；请先关闭 PowerPoint/WPS 后重试"
                            .to_string(),
                        Some(2) => "未检测到 PowerPoint/WPS（未安装或无法启动）".to_string(),
                        _ if stderr.is_empty() => {
                            format!("PowerPoint/WPS 转换失败（退出码 {:?}）", output.code)
                        }
                        _ => format!("PowerPoint/WPS 转换失败: {}", stderr),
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
            None,
            Vec::new(),
        ),
        "ppt" => {
            let (converted, notes) = try_convert_ppt_to_pptx(&path);
            match converted {
                Some(converted_path) => {
                    let mut warnings = notes;
                    warnings.push("转换时已禁用宏。".to_string());
                    let result = load_pptx(
                        &converted_path,
                        &path,
                        "ppt",
                        "ppt_converted",
                        Some(
                            "已通过本机 Office 转换引擎加载 .ppt（宏已禁用）；支持查看、全屏放映与编辑，保存时需另存为 .pptx。"
                                .to_string(),
                        ),
                        warnings,
                    );
                    // The converted copy contains the full original deck;
                    // never leave it sitting in the temp directory.
                    remove_converted_dir(&converted_path);
                    result
                }
                None => {
                    let engine_running = notes.iter().any(|n| n.contains("正在运行"));
                    let headline = if engine_running {
                        "PowerPoint/WPS 正在运行，为避免影响正在编辑的文档，未借用该实例转换旧版 .ppt。请先关闭 PowerPoint/WPS 后重试，或先将文件另存为 .pptx 后再打开。"
                    } else {
                        "本机未检测到可用的 PowerPoint/WPS/LibreOffice 转换引擎，无法打开旧版 .ppt 文件。请安装其中之一，或先将文件另存为 .pptx 后再打开。"
                    };
                    Err(format!(
                        "{}{}",
                        headline,
                        if notes.is_empty() {
                            String::new()
                        } else {
                            format!("（转换尝试结果：{}）", notes.join("；"))
                        }
                    ))
                }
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

    const PNG_1X1: [u8; 67] = [
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];

    fn slide_xml(body: &str) -> String {
        format!(
            r#"<?xml version="1.0"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><p:cSld><p:spTree>{}</p:spTree></p:cSld></p:sld>"#,
            body
        )
    }

    fn text_shape(text: &str) -> String {
        format!(
            r#"<p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>{}</a:t></a:r></a:p></p:txBody></p:sp>"#,
            text
        )
    }

    fn shape_texts(shapes: &[ShapeBuilder]) -> Vec<String> {
        shapes
            .iter()
            .flat_map(|s| s.paragraphs.iter())
            .flat_map(|p| p.runs.iter().map(|r| r.text.clone()))
            .collect()
    }

    #[test]
    fn parse_slide_shapes_text_and_image() {
        let (shapes, _, issues) = parse_slide_xml(SLIDE1.as_bytes(), &ThemeFonts::default());
        assert!(!issues.malformed);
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
    fn alternate_content_renders_choice_only() {
        let xml = slide_xml(&format!(
            r#"<mc:AlternateContent><mc:Choice Requires="x">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>{}"#,
            text_shape("Choice版"),
            text_shape("Fallback版"),
            text_shape("普通形状")
        ));
        let (shapes, _, issues) = parse_slide_xml(xml.as_bytes(), &ThemeFonts::default());
        assert!(!issues.malformed);
        assert_eq!(shape_texts(&shapes), vec!["Choice版", "普通形状"]);
    }

    #[test]
    fn br_empty_element_keeps_line_break() {
        let xml = slide_xml(
            r#"<p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>第一行</a:t></a:r><a:br/><a:r><a:t>第二行</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let (shapes, _, _) = parse_slide_xml(xml.as_bytes(), &ThemeFonts::default());
        assert_eq!(shape_texts(&shapes).join(""), "第一行\n第二行");
    }

    #[test]
    fn geometry_and_font_are_clamped() {
        let xml = slide_xml(
            r#"<p:sp><p:spPr><a:xfrm><a:off x="999999999999" y="-999999999999"/><a:ext cx="999999999999" cy="500000"/></a:xfrm></p:spPr><p:txBody><a:p><a:pPr lvl="99"/><a:r><a:rPr sz="999999"/><a:t>大</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let (shapes, _, _) = parse_slide_xml(xml.as_bytes(), &ThemeFonts::default());
        assert_eq!(shapes[0].x, MAX_COORD_EMU);
        assert_eq!(shapes[0].y, -MAX_COORD_EMU);
        assert_eq!(shapes[0].w, MAX_COORD_EMU);
        assert_eq!(shapes[0].paragraphs[0].level, MAX_PARA_LEVEL);
        assert_eq!(shapes[0].paragraphs[0].runs[0].font_size, Some(MAX_FONT_PT));
        let (x, y, w, h) = shape_fractions(&shapes[0], 12_192_000, 6_858_000);
        assert_eq!((x, y, w), (2.0, -1.0, 3.0));
        assert!(h > 0.0 && h <= 3.0);
    }

    #[test]
    fn malformed_slide_xml_is_flagged_not_swallowed() {
        let xml = slide_xml(&text_shape("完整"));
        let truncated = &xml.as_bytes()[..xml.len() - 30];
        let (_, _, issues) = parse_slide_xml(truncated, &ThemeFonts::default());
        assert!(issues.malformed);
        let (_, _, issues) = parse_slide_xml(b"<p:sld><p:sp><unclosed", &ThemeFonts::default());
        assert!(issues.malformed);
    }

    #[test]
    fn table_rows_and_cols_are_capped() {
        let mut rows = String::new();
        for i in 0..(MAX_TABLE_ROWS_PER_SHAPE + 50) {
            rows.push_str(&format!(
                "<a:tr>{}</a:tr>",
                "<a:tc><a:txBody><a:p><a:r><a:t>c</a:t></a:r></a:p></a:txBody></a:tc>".repeat(3)
            ));
            let _ = i;
        }
        let xml = slide_xml(&format!(
            r#"<p:graphicFrame><p:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></p:xfrm><a:graphic><a:graphicData><a:tbl>{}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#,
            rows
        ));
        let (shapes, _, issues) = parse_slide_xml(xml.as_bytes(), &ThemeFonts::default());
        assert_eq!(shapes[0].table_rows.len(), MAX_TABLE_ROWS_PER_SHAPE);
        assert!(issues.truncated);
    }

    #[test]
    fn resolve_target_absolute_percent_and_traversal() {
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "../media/image1.png").as_deref(),
            Some("ppt/media/image1.png")
        );
        // Package-absolute target resolves inside the package.
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "/ppt/media/image1.png").as_deref(),
            Some("ppt/media/image1.png")
        );
        // Percent-encoded names decode to the real entry name.
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "../media/my%20image%231.png").as_deref(),
            Some("ppt/media/my image#1.png")
        );
        assert_eq!(
            resolve_target("ppt/presentation.xml", "slides/slide1.xml").as_deref(),
            Some("ppt/slides/slide1.xml")
        );
        // External / scheme / UNC targets are never followed.
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "https://x/y.png"),
            None
        );
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "file:///etc/passwd"),
            None
        );
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "//server/share.png"),
            None
        );
        // Climbing out of the package is rejected, encoded or not.
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "../../../etc/passwd"),
            None
        );
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "%2e%2e/%2e%2e/%2e%2e/etc/passwd"),
            None
        );
        assert_eq!(
            resolve_target("ppt/slides/slide1.xml", "/../etc/passwd"),
            None
        );
    }

    #[test]
    fn image_dimensions_all_formats() {
        assert_eq!(image_dimensions(&PNG_1X1, "image/png"), Some((1, 1)));
        // GIF89a 320x200
        let mut gif = b"GIF89a".to_vec();
        gif.extend_from_slice(&320u16.to_le_bytes());
        gif.extend_from_slice(&200u16.to_le_bytes());
        assert_eq!(image_dimensions(&gif, "image/gif"), Some((320, 200)));
        // BMP 640x480 (top-down negative height)
        let mut bmp = vec![0u8; 54];
        bmp[0..2].copy_from_slice(b"BM");
        bmp[14..18].copy_from_slice(&40u32.to_le_bytes());
        bmp[18..22].copy_from_slice(&640i32.to_le_bytes());
        bmp[22..26].copy_from_slice(&(-480i32).to_le_bytes());
        assert_eq!(image_dimensions(&bmp, "image/bmp"), Some((640, 480)));
        // JPEG: SOI, APP0 segment, SOF0 1024x768
        let jpeg: [u8; 23] = [
            0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x00, 0x00, // APP0 len 4
            0xFF, 0xC0, 0x00, 0x0B, 0x08, 0x03, 0x00, 0x04, 0x00, 0x01, 0x01, 0x11, 0x00, 0xFF,
            0xD9,
        ];
        assert_eq!(image_dimensions(&jpeg, "image/jpeg"), Some((1024, 768)));
        // WebP VP8X 800x600 (stored minus one)
        let mut webp = b"RIFF\x1e\x00\x00\x00WEBPVP8X".to_vec();
        webp.extend_from_slice(&[10, 0, 0, 0, 0, 0, 0, 0]);
        webp.extend_from_slice(&799u32.to_le_bytes()[..3]);
        webp.extend_from_slice(&599u32.to_le_bytes()[..3]);
        assert_eq!(image_dimensions(&webp, "image/webp"), Some((800, 600)));
        // Magic/MIME mismatch (e.g. SVG renamed to .png) is rejected.
        assert_eq!(
            image_dimensions(b"<svg xmlns='x'></svg>", "image/png"),
            None
        );
        assert_eq!(image_dimensions(&PNG_1X1, "image/jpeg"), None);
        assert_eq!(image_dimensions(b"not an image", "image/png"), None);
    }

    #[test]
    fn image_pixel_and_size_caps() {
        assert!(image_pixels_fit(4000, 3000, 0));
        assert!(!image_pixels_fit(20000, 20000, 0)); // dimension + pixels
        assert!(!image_pixels_fit(8192, 8192, 0)); // 67MP > per-image cap
        assert!(!image_pixels_fit(4000, 3000, MAX_IMAGE_PIXELS_TOTAL)); // deck total
        assert!(image_size_fits(MAX_IMAGE_BYTES, MAX_IMAGE_TOTAL_BYTES));
        assert!(!image_size_fits(MAX_IMAGE_BYTES + 1, MAX_IMAGE_TOTAL_BYTES));
        assert!(!image_size_fits(1024, 512)); // over remaining budget
    }

    #[test]
    fn placeholder_default_layout_bands_do_not_overlap() {
        let title = default_placeholder_layout(Some("title"), 0, 1);
        assert!(title.1 < 0.1 && title.3 <= 0.2);
        let a = default_placeholder_layout(Some("body"), 0, 3);
        let b = default_placeholder_layout(Some("body"), 1, 3);
        let c = default_placeholder_layout(None, 2, 3);
        assert!(a.1 + a.3 <= b.1 && b.1 + b.3 <= c.1);
        assert!(c.1 + c.3 <= 1.0);
        // Single body placeholder gets most of the slide.
        let solo = default_placeholder_layout(Some("body"), 0, 1);
        assert!(solo.3 > 0.8);
    }

    #[test]
    fn com_script_distinguishes_running_and_only_quits_own_instance() {
        let ps = ppt_com_script(r"C:\Users\a'b\deck.ppt", r"C:\Temp\converted.pptx");
        assert!(ps.contains("exit 3"), "running-engine exit code");
        assert!(ps.contains("exit 2"), "no-engine exit code");
        assert!(ps.contains("GetActiveObject"));
        assert!(ps.contains("$saw_running=$true"));
        // Quit is guarded by ownership; the user's instance is released only.
        assert!(ps.contains("if ($own_app) { try { $app.Quit() }"));
        assert!(ps.contains("AutomationSecurity = 3"));
        // Single quotes in paths are escaped for PowerShell.
        assert!(ps.contains(r"C:\Users\a''b\deck.ppt"));
    }

    #[test]
    fn remove_converted_dir_only_removes_own_temp_dir() {
        let base = std::env::temp_dir().join(format!("liteoffice-ppt-test-{}", std::process::id()));
        let converted = base.join("converted.pptx");
        fs::create_dir_all(&base).unwrap();
        fs::write(&converted, b"x").unwrap();
        remove_converted_dir(&converted);
        assert!(!base.exists());

        let other = std::env::temp_dir().join(format!("someone-elses-{}", std::process::id()));
        let keep = other.join("converted.pptx");
        fs::create_dir_all(&other).unwrap();
        fs::write(&keep, b"x").unwrap();
        remove_converted_dir(&keep);
        assert!(keep.exists());
        let _ = fs::remove_dir_all(&other);
    }

    fn build_pptx(slide: &str, slide_rels: &str, extra: &[(&str, &[u8])]) -> Vec<u8> {
        let mut buf = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(std::io::Cursor::new(&mut buf));
            let opts = SimpleFileOptions::default();
            let add = |zip: &mut zip::ZipWriter<_>, name: &str, data: &[u8]| {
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
            add(&mut zip, "ppt/slides/slide1.xml", slide.as_bytes());
            if !slide_rels.is_empty() {
                add(
                    &mut zip,
                    "ppt/slides/_rels/slide1.xml.rels",
                    slide_rels.as_bytes(),
                );
            }
            for (name, data) in extra {
                add(&mut zip, name, data);
            }
            zip.finish().unwrap();
        }
        buf
    }

    fn load_bytes(bytes: Vec<u8>, tag: &str) -> PptDocumentData {
        let dir = std::env::temp_dir().join(format!(
            "liteoffice-ppt-test-{}-{}",
            std::process::id(),
            tag
        ));
        fs::create_dir_all(&dir).unwrap();
        let path = dir.join("demo.pptx");
        fs::write(&path, bytes).unwrap();
        let data = load_pptx(&path, &path, "pptx", "pptx_native", None, Vec::new()).unwrap();
        let _ = fs::remove_dir_all(&dir);
        data
    }

    #[test]
    fn load_minimal_pptx_end_to_end() {
        let rels = r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>"#;
        let data = load_bytes(
            build_pptx(SLIDE1, rels, &[("ppt/media/image1.png", &PNG_1X1)]),
            "minimal",
        );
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
    }

    #[test]
    fn load_placeholders_without_xfrm_get_default_bands() {
        let slide = slide_xml(
            r#"<p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>标题</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>正文一</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp><p:nvSpPr><p:nvPr><p:ph type="body" idx="2"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>正文二</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let data = load_bytes(build_pptx(&slide, "", &[]), "placeholder");
        let shapes = &data.slides[0].shapes;
        assert_eq!(shapes.len(), 3);
        assert!(shapes[0].y < 0.1, "title at top: {:?}", shapes[0].y);
        assert!(
            shapes[1].y + shapes[1].h <= shapes[2].y,
            "body bands stacked"
        );
        assert!(data.warnings.iter().any(|w| w.contains("占位符")));
    }

    #[test]
    fn load_same_image_twice_and_huge_pixel_image_skipped() {
        // PNG header declaring 20000x20000 in a tiny file.
        let mut huge = PNG_1X1.to_vec();
        huge[16..20].copy_from_slice(&20000u32.to_be_bytes());
        huge[20..24].copy_from_slice(&20000u32.to_be_bytes());
        let pic = |rid: &str, x: i64| {
            format!(
                r#"<p:pic><p:spPr><a:xfrm><a:off x="{}" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm></p:spPr><p:blipFill><a:blip r:embed="{}"/></p:blipFill></p:pic>"#,
                x, rid
            )
        };
        let slide = slide_xml(&format!(
            "{}{}{}",
            pic("rId2", 0),
            pic("rId2", 2000000),
            pic("rId3", 4000000)
        ));
        let rels = r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="/ppt/media/image1.png"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/huge.png"/></Relationships>"#;
        let data = load_bytes(
            build_pptx(
                &slide,
                rels,
                &[
                    ("ppt/media/image1.png", &PNG_1X1),
                    ("ppt/media/huge.png", &huge),
                ],
            ),
            "images",
        );
        let shapes = &data.slides[0].shapes;
        // Absolute target resolved; same image served twice from cache;
        // huge-pixel image dropped (its shape has nothing else to show).
        assert_eq!(shapes.len(), 2);
        assert_eq!(shapes[0].image_data_uri, shapes[1].image_data_uri);
        assert!(data.warnings.iter().any(|w| w.contains("像素尺寸过大")));
    }

    #[test]
    fn load_oversized_declared_image_skipped_by_precheck() {
        // 17MB of zeros behind a PNG header: declared size alone exceeds
        // the single-image cap, so it is skipped without decompression
        // in the image path (zip validation still verifies the package).
        let mut big = PNG_1X1.to_vec();
        big.resize(17 * 1024 * 1024, 0);
        let slide = slide_xml(
            r#"<p:pic><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm></p:spPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic>"#,
        );
        let rels = r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/big.png"/></Relationships>"#;
        let data = load_bytes(
            build_pptx(&slide, rels, &[("ppt/media/big.png", &big)]),
            "bigimage",
        );
        assert!(data.slides[0].shapes.is_empty());
        assert!(data.warnings.iter().any(|w| w.contains("超过大小上限")));
    }

    #[test]
    fn bodypr_norm_autofit_wrap_anchor_insets_and_ea_font() {
        // Regression (签约背景.pptx): a wide centered one-line frame
        // fitted by PowerPoint via normAutofit rendered at full size
        // and clipped at both slide edges; 宋体 ea font was dropped.
        let xml = slide_xml(
            r#"<p:sp><p:spPr><a:xfrm><a:off x="-609600" y="365125"/><a:ext cx="13411200" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr wrap="none" anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"><a:normAutofit fontScale="70000" lnSpcReduction="20000"/></a:bodyPr><a:p><a:pPr algn="ctr"><a:lnSpc><a:spcPct val="120000"/></a:lnSpc><a:defRPr sz="2000"><a:ea typeface="宋体"/></a:defRPr></a:pPr><a:r><a:rPr lang="zh-CN" sz="3200"><a:latin typeface="Calibri"/><a:ea typeface="SimSun"/></a:rPr><a:t>河南信儒实业集团有限公司  河南颐城科技生活服务有限公司</a:t></a:r><a:r><a:t>继承</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let (shapes, _, issues) = parse_slide_xml(xml.as_bytes(), &ThemeFonts::default());
        assert!(!issues.malformed);
        let shape = &shapes[0];
        assert!(shape.body.wrap_none);
        assert!(shape.body.norm_autofit);
        assert!((shape.body.font_scale - 0.7).abs() < 1e-9);
        assert_eq!(shape.body.anchor.as_deref(), Some("middle"));
        assert_eq!(shape.body.inset_l, 0);
        let para = &shape.paragraphs[0];
        // 1.2 line spacing with 20% autofit reduction.
        assert!((para.line_spacing.unwrap() - 0.96).abs() < 1e-9);
        let run = &para.runs[0];
        assert_eq!(run.latin_font.as_deref(), Some("Calibri"));
        assert_eq!(run.east_asian_font.as_deref(), Some("SimSun"));
        // Second run inherits size + ea font from pPr/defRPr.
        let inherited = &para.runs[1];
        assert_eq!(inherited.font_size, Some(20.0));
        assert_eq!(inherited.east_asian_font.as_deref(), Some("宋体"));
    }

    #[test]
    fn text_fit_applies_font_scale_and_shrinks_overflowing_line() {
        let mut paras = vec![PptParagraph {
            runs: vec![PptRun {
                text: "河南信儒实业集团有限公司河南颐城科技生活服务有限公司战略合作".to_string(),
                bold: false,
                italic: false,
                underline: false,
                font_size: Some(48.0),
                color: None,
                latin_font: None,
                east_asian_font: None,
            }],
            align: Some("center".to_string()),
            level: 0,
            line_spacing: None,
            space_before_pt: None,
            space_after_pt: None,
        }];
        let body = BodyProps {
            wrap_none: true,
            inset_l: 0,
            inset_r: 0,
            font_scale: 0.7,
            norm_autofit: true,
            ..Default::default()
        };
        // Box wider than the slide, centered: visible width is the
        // slide width (960pt), not the box width.
        apply_text_fit(
            &mut paras,
            &body,
            -0.1,
            1.2,
            12_192_000,
            &ThemeFonts::default(),
        );
        let size = paras[0].runs[0].font_size.unwrap();
        assert!(size < 48.0 * 0.7, "shrunk past fontScale: {size}");
        let est: f64 = paras[0].runs[0]
            .text
            .chars()
            .map(char_width_em)
            .sum::<f64>()
            * size;
        assert!(est <= 960.0 + 1.0, "estimated width fits slide: {est}");
        // Theme default fonts filled in.
        let theme = ThemeFonts {
            minor_latin: Some("Calibri".to_string()),
            minor_ea: Some("宋体".to_string()),
            ..Default::default()
        };
        apply_text_fit(&mut paras, &body, 0.0, 1.0, 12_192_000, &theme);
        assert_eq!(paras[0].runs[0].east_asian_font.as_deref(), Some("宋体"));
    }

    #[test]
    fn theme_tokens_and_lst_style_defaults_resolve() {
        let theme = parse_theme_fonts(
            br#"<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface="SimSun"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#,
        );
        assert_eq!(theme.major_ea.as_deref(), Some("SimSun"));
        let xml = slide_xml(
            r#"<p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="2800" b="1"><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>主题标题</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let (shapes, _, _) = parse_slide_xml(xml.as_bytes(), &theme);
        let para = &shapes[0].paragraphs[0];
        assert_eq!(para.align.as_deref(), Some("center"));
        let run = &para.runs[0];
        assert_eq!(run.font_size, Some(28.0));
        assert!(run.bold);
        assert_eq!(run.latin_font.as_deref(), Some("Calibri Light"));
        assert_eq!(run.east_asian_font.as_deref(), Some("SimSun"));
    }

    #[test]
    fn group_transform_scales_child_geometry_and_font() {
        // Group maps child space 12192000 wide onto half the slide;
        // child at x=6096000 w=6096000 must land at slide x=0.25 w=0.25
        // (fractions of 12192000) with font halved.
        let xml = slide_xml(
            r#"<p:grpSp><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6096000" cy="3429000"/><a:chOff x="0" y="0"/><a:chExt cx="12192000" cy="6858000"/></a:xfrm></p:grpSpPr><p:sp><p:spPr><a:xfrm><a:off x="6096000" y="0"/><a:ext cx="6096000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="3200"/><a:t>组内文字</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp>"#,
        );
        let (shapes, _, issues) = parse_slide_xml(xml.as_bytes(), &ThemeFonts::default());
        assert!(!issues.malformed);
        assert_eq!(shapes.len(), 1);
        assert_eq!(shapes[0].x, 3_048_000);
        assert_eq!(shapes[0].w, 3_048_000);
        assert_eq!(shapes[0].paragraphs[0].runs[0].font_size, Some(16.0));
    }

    #[test]
    fn load_autofit_deck_scales_font_and_keeps_ea_typeface() {
        let slide = slide_xml(
            r#"<p:sp><p:spPr><a:xfrm><a:off x="-609600" y="365125"/><a:ext cx="13411200" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr wrap="none" anchor="ctr" lIns="0" rIns="0"><a:normAutofit fontScale="70000"/></a:bodyPr><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="3200"><a:ea typeface="SimSun"/></a:rPr><a:t>河南信儒实业集团有限公司  河南颐城科技生活服务有限公司</a:t></a:r></a:p></p:txBody></p:sp>"#,
        );
        let theme = br#"<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface="SimSun"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="SimSun"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#;
        let data = load_bytes(
            build_pptx(&slide, "", &[("ppt/theme/theme1.xml", theme)]),
            "autofit",
        );
        let shape = &data.slides[0].shapes[0];
        assert!(shape.wrap_none);
        assert_eq!(shape.anchor.as_deref(), Some("middle"));
        let run = &shape.paragraphs[0].runs[0];
        assert_eq!(run.east_asian_font.as_deref(), Some("SimSun"));
        // 32pt at 70% autofit = 22.4pt, estimated width fits the slide.
        let size = run.font_size.unwrap();
        assert!((size - 22.4).abs() < 0.01, "fontScale applied: {size}");
    }

    #[test]
    fn load_malformed_slide_warns_but_loads() {
        let mut slide = slide_xml(&text_shape("还能读"));
        slide.truncate(slide.len() - 20); // cut closing tags
        let data = load_bytes(build_pptx(&slide, "", &[]), "malformed");
        assert_eq!(data.slides.len(), 1);
        assert!(data.warnings.iter().any(|w| w.contains("XML 损坏")));
    }

    #[test]
    fn ppt_parse_preserves_bg_and_border_separately() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<p:cSld>
  <p:bg><p:bgPr><a:solidFill><a:srgbClr val="1E293B"/></a:solidFill></p:bgPr></p:bg>
  <p:spTree>
    <p:sp>
      <p:spPr>
        <a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="3000000" cy="2000000"/></a:xfrm>
        <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill>
        <a:ln w="25400"><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></a:ln>
      </p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="2000" u="sng"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>卡片</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree>
</p:cSld>
</p:sld>"#;
        let (shapes, bg, issues) = parse_slide_xml(xml.as_bytes(), &ThemeFonts::default());
        assert!(!issues.malformed);
        assert_eq!(bg.as_deref(), Some("#1E293B"));
        assert_eq!(shapes.len(), 1);
        assert_eq!(shapes[0].shape_preset.as_deref(), Some("roundRect"));
        assert_eq!(shapes[0].fill_color.as_deref(), Some("#EFF6FF"));
        assert_eq!(shapes[0].border_color.as_deref(), Some("#2563EB"));
        assert!((shapes[0].border_width_pt.unwrap() - 2.0).abs() < 1e-6);
        let run = &shapes[0].paragraphs[0].runs[0];
        assert!(run.underline);
        assert_eq!(run.color.as_deref(), Some("#0F172A"));
    }
}
