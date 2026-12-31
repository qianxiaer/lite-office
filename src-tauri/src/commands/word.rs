use crate::commands::common::{
    atomic_replace, check_existing_file, check_not_externally_modified, cleanup_stale_temp_dirs,
    create_private_temp_dir, extension_of, file_modified_ms, powershell_path, read_limited,
    run_blocking, run_with_timeout, sanitize_xml_text, soffice_candidates, validate_path_with_ext,
    validate_zip_package, TempFileGuard, MAX_BLOCKS, MAX_BLOCK_TEXT_CHARS, MAX_FILE_BYTES,
    MAX_XML_BYTES, MAX_ZIP_ENTRY_BYTES,
};
use crate::models::{
    CreateDocxBlock, CreateDocxRequest, DocxBlock, PatchDocxRequest, WordDocumentData,
};
use base64::engine::general_purpose::STANDARD as BASE64;
use base64::Engine;
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::reader::Reader;
use quick_xml::writer::Writer;
use std::collections::{HashMap, HashSet};
use std::fs::{self, File};
use std::io::{Cursor, Write};
use std::path::{Path, PathBuf};
use std::process::Command;
use std::time::Duration;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[cfg(target_os = "windows")]
use std::os::windows::process::CommandExt;

#[cfg(target_os = "windows")]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

const CONVERT_TIMEOUT: Duration = Duration::from_secs(90);
const MAX_PARA_DEPTH: usize = 64;

/// Local-name matching must not swallow DrawingML paragraphs (<a:p>/<a:t>
/// inside shapes): counting those as body paragraphs makes them editable
/// in the safe-edit view, and patching one would write <w:r> inside <a:p>,
/// corrupting the document. WordprocessingML elements are unprefixed or
/// carry the w: prefix (or a generator-specific prefix bound to the same
/// namespace); known foreign prefixes are excluded.
fn is_word_elem(name: &quick_xml::name::QName, local: &[u8]) -> bool {
    if name.local_name().as_ref() != local {
        return false;
    }
    match name.prefix() {
        None => true,
        Some(prefix) => !matches!(
            prefix.as_ref(),
            b"a" | b"p" | b"wp" | b"wps" | b"w14" | b"w15" | b"mc" | b"o" | b"v" | b"pic"
                | b"x14" | b"w10" | b"m"
        ),
    }
}

fn dedup_warnings(warnings: &mut Vec<String>) {
    let mut seen = HashSet::new();
    warnings.retain(|w| seen.insert(w.clone()));
}

fn extract_file_name(path: &Path) -> String {
    path.file_name()
        .and_then(|n| n.to_str())
        .unwrap_or("未命名文档")
        .to_string()
}

fn read_zip_entry_limited(
    archive: &mut ZipArchive<File>,
    name: &str,
    limit: u64,
) -> Result<Vec<u8>, String> {
    let entry = archive
        .by_name(name)
        .map_err(|_| format!("该 .docx 缺少 {}", name))?;
    read_limited(entry, limit, name)
}

fn read_document_xml(docx_path: &Path) -> Result<Vec<u8>, String> {
    let file = File::open(docx_path).map_err(|e| format!("打开 .docx 文件失败: {}", e))?;
    let mut archive =
        ZipArchive::new(file).map_err(|e| format!("无效的 .docx 压缩包结构: {}", e))?;
    read_zip_entry_limited(&mut archive, "word/document.xml", MAX_XML_BYTES)
}

fn read_styles_xml_optional(docx_path: &Path) -> Option<Vec<u8>> {
    let file = File::open(docx_path).ok()?;
    let mut archive = ZipArchive::new(file).ok()?;
    let entry = archive.by_name("word/styles.xml").ok()?;
    read_limited(entry, MAX_XML_BYTES, "word/styles.xml").ok()
}

fn infer_heading_level_from_label(raw: &str) -> Option<u8> {
    let trimmed = raw.trim();
    let lower = trimmed.to_ascii_lowercase();
    if lower == "title" || trimmed == "标题" {
        return Some(1);
    }
    for prefix in ["heading", "标题"] {
        if let Some(rest) = lower.strip_prefix(prefix) {
            let num_part = rest.trim();
            if let Ok(n) = num_part.parse::<u8>() {
                if (1..=6).contains(&n) {
                    return Some(n);
                }
            }
        }
    }
    None
}

#[derive(Default, Clone)]
struct StyleMeta {
    name: Option<String>,
    based_on: Option<String>,
    outline_level: Option<u8>,
}

fn parse_styles_outline_map(styles_xml: &[u8]) -> HashMap<String, u8> {
    let mut raw_styles: HashMap<String, StyleMeta> = HashMap::new();
    let mut reader = Reader::from_reader(styles_xml);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut cur_id: Option<String> = None;
    let mut cur_meta = StyleMeta::default();

    let extract_val = |e: &BytesStart| -> Option<String> {
        for attr in e.attributes().flatten() {
            if attr.key.local_name().as_ref() == b"val" {
                return Some(String::from_utf8_lossy(&attr.value).into_owned());
            }
        }
        None
    };
    let extract_attr = |e: &BytesStart, key: &[u8]| -> Option<String> {
        for attr in e.attributes().flatten() {
            if attr.key.local_name().as_ref() == key {
                return Some(String::from_utf8_lossy(&attr.value).into_owned());
            }
        }
        None
    };

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                if is_word_elem(&e.name(), b"style") {
                    let is_para = extract_attr(&e, b"type")
                        .map(|t| t == "paragraph")
                        .unwrap_or(true);
                    if is_para {
                        cur_id = extract_attr(&e, b"styleId");
                        cur_meta = StyleMeta::default();
                    } else {
                        cur_id = None;
                    }
                } else if cur_id.is_some() {
                    if is_word_elem(&e.name(), b"name") {
                        cur_meta.name = extract_val(&e);
                    } else if is_word_elem(&e.name(), b"basedOn") {
                        cur_meta.based_on = extract_val(&e);
                    } else if is_word_elem(&e.name(), b"outlineLvl") {
                        if let Some(lvl) = extract_val(&e).and_then(|v| v.parse::<u8>().ok()) {
                            if lvl < 6 {
                                cur_meta.outline_level = Some(lvl + 1);
                            }
                        }
                    }
                }
            }
            Ok(Event::Empty(e)) => {
                if cur_id.is_some() {
                    if is_word_elem(&e.name(), b"name") {
                        cur_meta.name = extract_val(&e);
                    } else if is_word_elem(&e.name(), b"basedOn") {
                        cur_meta.based_on = extract_val(&e);
                    } else if is_word_elem(&e.name(), b"outlineLvl") {
                        if let Some(lvl) = extract_val(&e).and_then(|v| v.parse::<u8>().ok()) {
                            if lvl < 6 {
                                cur_meta.outline_level = Some(lvl + 1);
                            }
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                if is_word_elem(&e.name(), b"style") {
                    if let Some(id) = cur_id.take() {
                        if cur_meta.outline_level.is_none() {
                            cur_meta.outline_level = cur_meta
                                .name
                                .as_deref()
                                .and_then(infer_heading_level_from_label)
                                .or_else(|| infer_heading_level_from_label(&id));
                        }
                        raw_styles.insert(id, std::mem::take(&mut cur_meta));
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    let mut resolved = HashMap::new();
    for id in raw_styles.keys() {
        let mut cursor = Some(id.as_str());
        for _ in 0..8 {
            let Some(cid) = cursor else { break };
            let Some(meta) = raw_styles.get(cid) else {
                break;
            };
            if let Some(lvl) = meta.outline_level {
                resolved.insert(id.clone(), lvl);
                break;
            }
            cursor = meta.based_on.as_deref();
        }
    }
    resolved
}

#[derive(Clone, Debug)]
struct HeadingStyleIds {
    normal: Option<String>,
    h1: String,
    h2: String,
    h3: String,
    h1_defined: bool,
    h2_defined: bool,
    h3_defined: bool,
}

impl Default for HeadingStyleIds {
    fn default() -> Self {
        Self {
            normal: None,
            h1: "Heading1".to_string(),
            h2: "Heading2".to_string(),
            h3: "Heading3".to_string(),
            h1_defined: false,
            h2_defined: false,
            h3_defined: false,
        }
    }
}

impl HeadingStyleIds {
    fn pstyle_for(&self, heading_level: u8) -> Option<&str> {
        match heading_level {
            0 => self.normal.as_deref(),
            1 => Some(self.h1.as_str()),
            2 => Some(self.h2.as_str()),
            3 => Some(self.h3.as_str()),
            _ => None,
        }
    }

    fn needs_outline_fallback(&self, heading_level: u8) -> bool {
        match heading_level {
            1 => !self.h1_defined,
            2 => !self.h2_defined,
            3 => !self.h3_defined,
            _ => false,
        }
    }
}

fn parse_heading_style_ids(styles_xml: Option<&[u8]>) -> HeadingStyleIds {
    let mut out = HeadingStyleIds::default();
    let Some(xml) = styles_xml else {
        return out;
    };

    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut cur_id: Option<String> = None;
    let mut cur_is_default = false;
    let mut cur_name: Option<String> = None;
    let mut cur_outline: Option<u8> = None;

    let mut fallback_h: [Option<String>; 3] = [None, None, None];
    let mut exact_h: [Option<String>; 3] = [None, None, None];

    let extract_val = |e: &BytesStart| -> Option<String> {
        for attr in e.attributes().flatten() {
            if attr.key.local_name().as_ref() == b"val" {
                return Some(String::from_utf8_lossy(&attr.value).into_owned());
            }
        }
        None
    };
    let extract_attr = |e: &BytesStart, key: &[u8]| -> Option<String> {
        for attr in e.attributes().flatten() {
            if attr.key.local_name().as_ref() == key {
                return Some(String::from_utf8_lossy(&attr.value).into_owned());
            }
        }
        None
    };

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                if is_word_elem(&e.name(), b"style") {
                    let is_para = extract_attr(&e, b"type")
                        .map(|t| t == "paragraph")
                        .unwrap_or(true);
                    if is_para {
                        cur_id = extract_attr(&e, b"styleId");
                        cur_is_default = extract_attr(&e, b"default")
                            .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
                            .unwrap_or(false);
                        cur_name = None;
                        cur_outline = None;
                    } else {
                        cur_id = None;
                    }
                } else if cur_id.is_some() {
                    if is_word_elem(&e.name(), b"name") {
                        cur_name = extract_val(&e);
                    } else if is_word_elem(&e.name(), b"outlineLvl") {
                        if let Some(lvl) = extract_val(&e).and_then(|v| v.parse::<u8>().ok()) {
                            if lvl < 3 {
                                cur_outline = Some(lvl + 1);
                            }
                        }
                    }
                }
            }
            Ok(Event::Empty(e)) => {
                if cur_id.is_some() {
                    if is_word_elem(&e.name(), b"name") {
                        cur_name = extract_val(&e);
                    } else if is_word_elem(&e.name(), b"outlineLvl") {
                        if let Some(lvl) = extract_val(&e).and_then(|v| v.parse::<u8>().ok()) {
                            if lvl < 3 {
                                cur_outline = Some(lvl + 1);
                            }
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                if is_word_elem(&e.name(), b"style") {
                    if let Some(id) = cur_id.take() {
                        let name_lower = cur_name
                            .as_deref()
                            .map(|s| s.trim().to_ascii_lowercase())
                            .unwrap_or_default();
                        if cur_is_default
                            || id.eq_ignore_ascii_case("Normal")
                            || name_lower == "normal"
                            || cur_name.as_deref().map(|s| s.trim() == "正文").unwrap_or(false)
                        {
                            if out.normal.is_none() || id.eq_ignore_ascii_case("Normal") {
                                out.normal = Some(id.clone());
                            }
                        }
                        if let Some(lvl) = cur_name
                            .as_deref()
                            .and_then(infer_heading_level_from_label)
                            .filter(|&n| (1..=3).contains(&n))
                        {
                            let idx = (lvl - 1) as usize;
                            let is_canonical = name_lower == format!("heading {}", lvl)
                                || cur_name
                                    .as_deref()
                                    .map(|s| s.trim() == format!("标题 {}", lvl) || s.trim() == format!("标题{}", lvl))
                                    .unwrap_or(false);
                            if is_canonical || exact_h[idx].is_none() {
                                exact_h[idx] = Some(id.clone());
                            }
                        } else if let Some(lvl) = cur_outline.filter(|&n| (1..=3).contains(&n)) {
                            let idx = (lvl - 1) as usize;
                            if fallback_h[idx].is_none() {
                                fallback_h[idx] = Some(id.clone());
                            }
                        } else if let Some(lvl) =
                            infer_heading_level_from_label(&id).filter(|&n| (1..=3).contains(&n))
                        {
                            let idx = (lvl - 1) as usize;
                            if fallback_h[idx].is_none() {
                                fallback_h[idx] = Some(id.clone());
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

    if let Some(id) = exact_h[0].take().or_else(|| fallback_h[0].take()) {
        out.h1 = id;
        out.h1_defined = true;
    }
    if let Some(id) = exact_h[1].take().or_else(|| fallback_h[1].take()) {
        out.h2 = id;
        out.h2_defined = true;
    }
    if let Some(id) = exact_h[2].take().or_else(|| fallback_h[2].take()) {
        out.h3 = id;
        out.h3_defined = true;
    }
    out
}

/// Parts whose text the safe-edit view cannot show; surfaced as warnings
/// instead of silently pretending the document is only its body paragraphs.
fn unsupported_part_warnings(entry_names: &[String]) -> Vec<String> {
    let mut warnings = Vec::new();
    let has = |pred: &dyn Fn(&str) -> bool| entry_names.iter().any(|n| pred(&n.to_ascii_lowercase()));
    if has(&|n| n.starts_with("word/header") || n.starts_with("word/footer")) {
        warnings.push("该文档包含页眉/页脚，安全改字视图不显示这部分文字（保存时原样保留）。".to_string());
    }
    if has(&|n| n == "word/footnotes.xml" || n == "word/endnotes.xml") {
        warnings.push("该文档包含脚注/尾注，安全改字视图不显示这部分文字（保存时原样保留）。".to_string());
    }
    if has(&|n| n == "word/comments.xml") {
        warnings.push("该文档包含批注，安全改字视图不显示批注内容（保存时原样保留）。".to_string());
    }
    if has(&|n| n.contains("vbaproject") || n.contains("vbadata")) {
        warnings.push("该文档包含宏（VBA）。LiteOffice 不会执行宏，保存时会移除宏部件。".to_string());
    }
    if has(&|n| n.starts_with("word/embeddings/") || n.starts_with("word/activex/")) {
        warnings.push("该文档包含嵌入对象/ActiveX 控件，LiteOffice 不会运行它们。".to_string());
    }
    warnings
}

pub struct ParsedBlocks {
    pub blocks: Vec<DocxBlock>,
    pub warnings: Vec<String>,
}

struct ParaFrame {
    id: usize,
    text: String,
    style: Option<String>,
    outline_level: Option<u8>,
    table: Option<(usize, usize, usize)>, // table_index, row, col
}

struct TableFrame {
    index: usize,
    row: usize,
    col: usize,
}

fn parse_blocks_from_document_xml(xml_bytes: &[u8]) -> Result<ParsedBlocks, String> {
    parse_blocks_from_document_xml_with_styles(xml_bytes, &HashMap::new())
}

/// Parse body paragraphs with a proper nesting stack (text boxes and nested
/// tables contain <w:p> inside <w:p>); ids are assigned in start-tag order so
/// the patcher below agrees on numbering. mc:Fallback duplicates are skipped.
fn parse_blocks_from_document_xml_with_styles(
    xml_bytes: &[u8],
    style_outline: &HashMap<String, u8>,
) -> Result<ParsedBlocks, String> {
    let mut reader = Reader::from_reader(xml_bytes);
    reader.config_mut().trim_text(false);

    let mut blocks: Vec<DocxBlock> = Vec::new();
    let mut buf = Vec::new();
    let mut next_id = 0usize;
    let mut para_stack: Vec<ParaFrame> = Vec::new();
    let mut table_stack: Vec<TableFrame> = Vec::new();
    let mut table_counter = 0usize;
    let mut tc_depth = 0usize;
    let mut t_depth = 0usize;
    let mut fallback_depth = 0usize;
    let mut dropped_text_events = 0usize;
    let mut truncated = false;
    let mut text_truncated = false;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    if local.as_ref() == b"Fallback" {
                        fallback_depth += 1;
                    }
                    buf.clear();
                    continue;
                }
                match local.as_ref() {
                    b"Fallback" => fallback_depth = 1,
                    b"tbl" if is_word_elem(&e.name(), b"tbl") => {
                        table_counter += 1;
                        table_stack.push(TableFrame {
                            index: table_counter,
                            row: 0,
                            col: 0,
                        });
                    }
                    b"tr" if is_word_elem(&e.name(), b"tr") => {
                        if let Some(t) = table_stack.last_mut() {
                            t.row = t.row.saturating_add(1);
                            t.col = 0;
                        }
                    }
                    b"tc" if is_word_elem(&e.name(), b"tc") => {
                        tc_depth += 1;
                        if let Some(t) = table_stack.last_mut() {
                            t.col = t.col.saturating_add(1);
                        }
                    }
                    b"p" if is_word_elem(&e.name(), b"p") => {
                        if para_stack.len() >= MAX_PARA_DEPTH {
                            return Err("文档段落嵌套过深，已拒绝解析".to_string());
                        }
                        let table = if tc_depth > 0 {
                            table_stack.last().map(|t| (t.index, t.row, t.col))
                        } else {
                            None
                        };
                        para_stack.push(ParaFrame {
                            id: next_id,
                            text: String::new(),
                            style: None,
                            outline_level: None,
                            table,
                        });
                        next_id += 1;
                    }
                    b"pStyle" if is_word_elem(&e.name(), b"pStyle") => {
                        if let Some(frame) = para_stack.last_mut() {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == b"val" {
                                    frame.style =
                                        Some(String::from_utf8_lossy(&attr.value).into_owned());
                                }
                            }
                        }
                    }
                    b"outlineLvl" if is_word_elem(&e.name(), b"outlineLvl") => {
                        if let Some(frame) = para_stack.last_mut() {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == b"val" {
                                    if let Ok(lvl) = String::from_utf8_lossy(&attr.value).parse::<u8>() {
                                        if lvl < 6 {
                                            frame.outline_level = Some(lvl + 1);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    b"t" if is_word_elem(&e.name(), b"t") => t_depth += 1,
                    b"tab" if is_word_elem(&e.name(), b"tab") => {
                        if let Some(frame) = para_stack.last_mut() {
                            frame.text.push('\t');
                        }
                    }
                    b"br" | b"cr" if is_word_elem(&e.name(), local.as_ref()) => {
                        if let Some(frame) = para_stack.last_mut() {
                            frame.text.push('\n');
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                if fallback_depth > 0 {
                    buf.clear();
                    continue;
                }
                let local = e.name().local_name();
                match local.as_ref() {
                    b"pStyle" if is_word_elem(&e.name(), b"pStyle") => {
                        if let Some(frame) = para_stack.last_mut() {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == b"val" {
                                    frame.style =
                                        Some(String::from_utf8_lossy(&attr.value).into_owned());
                                }
                            }
                        }
                    }
                    b"outlineLvl" if is_word_elem(&e.name(), b"outlineLvl") => {
                        if let Some(frame) = para_stack.last_mut() {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == b"val" {
                                    if let Ok(lvl) = String::from_utf8_lossy(&attr.value).parse::<u8>() {
                                        if lvl < 6 {
                                            frame.outline_level = Some(lvl + 1);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    b"tab" if is_word_elem(&e.name(), b"tab") => {
                        if let Some(frame) = para_stack.last_mut() {
                            frame.text.push('\t');
                        }
                    }
                    b"br" | b"cr" if is_word_elem(&e.name(), local.as_ref()) => {
                        if let Some(frame) = para_stack.last_mut() {
                            frame.text.push('\n');
                        }
                    }
                    b"p" if is_word_elem(&e.name(), b"p") => {
                        // Self-closing empty paragraph still occupies an id.
                        let table = if tc_depth > 0 {
                            table_stack.last().map(|t| (t.index, t.row, t.col))
                        } else {
                            None
                        };
                        if blocks.len() < MAX_BLOCKS {
                            blocks.push(DocxBlock {
                                id: next_id,
                                kind: if table.is_some() {
                                    "table_cell".to_string()
                                } else {
                                    "paragraph".to_string()
                                },
                                table_index: table.map(|t| t.0),
                                row_index: table.map(|t| t.1),
                                col_index: table.map(|t| t.2),
                                text: String::new(),
                                style_hint: None,
                                outline_level: None,
                            });
                        } else {
                            truncated = true;
                        }
                        next_id += 1;
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(e)) => {
                if fallback_depth == 0 && t_depth > 0 {
                    if let Some(frame) = para_stack.last_mut() {
                        match e.unescape() {
                            Ok(t) => {
                                if frame.text.chars().count() < MAX_BLOCK_TEXT_CHARS {
                                    frame.text.push_str(&t);
                                } else {
                                    text_truncated = true;
                                }
                            }
                            Err(_) => dropped_text_events += 1,
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    if local.as_ref() == b"Fallback" {
                        fallback_depth -= 1;
                    }
                    buf.clear();
                    continue;
                }
                match local.as_ref() {
                    b"t" if is_word_elem(&e.name(), b"t") => t_depth = t_depth.saturating_sub(1),
                    b"p" if is_word_elem(&e.name(), b"p") => {
                        if let Some(frame) = para_stack.pop() {
                            if blocks.len() < MAX_BLOCKS {
                                let resolved_outline = frame
                                    .outline_level
                                    .or_else(|| {
                                        frame
                                            .style
                                            .as_deref()
                                            .and_then(|s| style_outline.get(s).copied())
                                    })
                                    .or_else(|| {
                                        frame
                                            .style
                                            .as_deref()
                                            .and_then(infer_heading_level_from_label)
                                    });
                                blocks.push(DocxBlock {
                                    id: frame.id,
                                    kind: if frame.table.is_some() {
                                        "table_cell".to_string()
                                    } else {
                                        "paragraph".to_string()
                                    },
                                    table_index: frame.table.map(|t| t.0),
                                    row_index: frame.table.map(|t| t.1),
                                    col_index: frame.table.map(|t| t.2),
                                    text: frame.text,
                                    style_hint: frame.style,
                                    outline_level: resolved_outline,
                                });
                            } else {
                                truncated = true;
                            }
                        }
                    }
                    b"tc" if is_word_elem(&e.name(), b"tc") => tc_depth = tc_depth.saturating_sub(1),
                    b"tbl" if is_word_elem(&e.name(), b"tbl") => {
                        table_stack.pop();
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(format!("解析 document.xml 出错: {}", e)),
            _ => {}
        }
        buf.clear();
    }

    // Nested paragraphs finish before their parents; restore document order.
    blocks.sort_by_key(|b| b.id);

    let mut warnings = Vec::new();
    if dropped_text_events > 0 {
        warnings.push(format!(
            "有 {} 处文字因 XML 转义损坏无法读取，预览/改字中可能缺字；保存前请核对。",
            dropped_text_events
        ));
    }
    if truncated {
        warnings.push(format!(
            "文档段落超过 {} 段，安全改字视图仅显示前 {} 段。",
            MAX_BLOCKS, MAX_BLOCKS
        ));
    }
    if text_truncated {
        warnings.push(
            "有段落文字过长，安全改字视图中已截断显示；请勿直接保存该段，以免截断部分丢失。"
                .to_string(),
        );
    }
    Ok(ParsedBlocks { blocks, warnings })
}

fn normalize_hex_rgb(raw: &str) -> Result<String, String> {
    let hex = raw.trim().trim_start_matches('#');
    if hex.len() != 6 || !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        return Err("文字颜色格式应为 #RRGGBB".to_string());
    }
    Ok(hex.to_ascii_uppercase())
}

fn normalize_ooxml_align(raw: &str) -> Result<&'static str, String> {
    match raw.trim().to_ascii_lowercase().as_str() {
        "left" => Ok("left"),
        "center" => Ok("center"),
        "right" => Ok("right"),
        "justify" | "both" => Ok("both"),
        _ => Err("不支持的段落对齐方式".to_string()),
    }
}

#[derive(Clone, Debug, Default)]
struct PatchTextData {
    text: String,
    font_family: Option<String>,
    font_size: Option<f64>,
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<bool>,
    color: Option<String>,
    align: Option<&'static str>,
    heading_level: Option<u8>,
    delete: bool,
    preserve_self: bool,
    insert_after: Vec<PatchTextData>,
}

impl PatchTextData {
    fn has_ppr_edits(&self, heading_styles: &HeadingStyleIds) -> bool {
        if self.align.is_some() {
            return true;
        }
        if let Some(lvl) = self.heading_level {
            if heading_styles.pstyle_for(lvl).is_some()
                || heading_styles.needs_outline_fallback(lvl)
            {
                return true;
            }
        }
        false
    }
}

struct PatchParaFrame {
    #[allow(dead_code)]
    id: usize,
    patch: Option<PatchTextData>,
    written: bool,
    first_text_rpr: Option<Vec<Event<'static>>>,
    has_ppr: bool,
    ppr_depth: usize,
    ppr_skip_depth: usize,
    ppr_written_style: bool,
    ppr_written_align: bool,
    ppr_written_outline: bool,
}

#[derive(Default, Clone, Copy)]
struct ParaSafety {
    tc_id: Option<usize>,
    nested_in_para: bool,
    has_nested_para: bool,
    has_sect_pr: bool,
    has_media: bool,
}

struct DocSafetyScan {
    paras: HashMap<usize, ParaSafety>,
    tc_para_counts: HashMap<usize, usize>,
    body_top_para_count: usize,
}

struct PatchXmlOutcome {
    xml: Vec<u8>,
    physically_deleted: HashSet<usize>,
    degraded_deletes: usize,
}

struct RunCapture {
    depth: usize,
    start: BytesStart<'static>,
    events: Vec<Event<'static>>,
    has_text: bool,
    has_media: bool,
    in_rpr: bool,
    captured_rpr: Vec<Event<'static>>,
    media_depth: usize,
}

fn write_rpr_with_overrides(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    rpr: &Option<Vec<Event<'static>>>,
    patch: &PatchTextData,
) -> Result<(), String> {
    let has_any = patch.font_family.is_some()
        || patch.font_size.is_some()
        || patch.bold.is_some()
        || patch.italic.is_some()
        || patch.underline.is_some()
        || patch.color.is_some();
    if !has_any {
        if let Some(evs) = rpr {
            for ev in evs {
                writer.write_event(ev.clone()).map_err(|e| e.to_string())?;
            }
        }
        return Ok(());
    }

    writer
        .write_event(Event::Start(BytesStart::new("w:rPr")))
        .map_err(|e| e.to_string())?;

    if let Some(evs) = rpr {
        if evs.len() >= 2 {
            let mut skip_depth = 0usize;
            for ev in &evs[1..evs.len() - 1] {
                let local = match ev {
                    Event::Start(e) | Event::Empty(e) => Some(e.name().local_name().as_ref().to_vec()),
                    Event::End(e) => Some(e.name().local_name().as_ref().to_vec()),
                    _ => None,
                };
                let should_strip = matches!(
                    local.as_deref(),
                    Some(b"rFonts") if patch.font_family.is_some()
                ) || matches!(
                    local.as_deref(),
                    Some(b"b" | b"bCs") if patch.bold.is_some()
                ) || matches!(
                    local.as_deref(),
                    Some(b"i" | b"iCs") if patch.italic.is_some()
                ) || matches!(
                    local.as_deref(),
                    Some(b"u") if patch.underline.is_some()
                ) || matches!(
                    local.as_deref(),
                    Some(b"color") if patch.color.is_some()
                ) || matches!(
                    local.as_deref(),
                    Some(b"sz" | b"szCs") if patch.font_size.is_some()
                );
                match ev {
                    Event::Start(_) => {
                        if skip_depth > 0 {
                            skip_depth += 1;
                            continue;
                        }
                        if should_strip {
                            skip_depth = 1;
                            continue;
                        }
                    }
                    Event::Empty(_) => {
                        if skip_depth > 0 || should_strip {
                            continue;
                        }
                    }
                    Event::End(_) => {
                        if skip_depth > 0 {
                            skip_depth -= 1;
                            continue;
                        }
                    }
                    _ if skip_depth > 0 => continue,
                    _ => {}
                }
                writer.write_event(ev.clone()).map_err(|e| e.to_string())?;
            }
        }
    }

    if let Some(fname) = patch.font_family.as_deref() {
        let mut rf = BytesStart::new("w:rFonts");
        rf.push_attribute(("w:ascii", fname));
        rf.push_attribute(("w:eastAsia", fname));
        rf.push_attribute(("w:hAnsi", fname));
        writer.write_event(Event::Empty(rf)).map_err(|e| e.to_string())?;
    }
    if let Some(bold) = patch.bold {
        for tag in ["w:b", "w:bCs"] {
            let mut el = BytesStart::new(tag);
            if !bold {
                el.push_attribute(("w:val", "0"));
            }
            writer.write_event(Event::Empty(el)).map_err(|e| e.to_string())?;
        }
    }
    if let Some(italic) = patch.italic {
        for tag in ["w:i", "w:iCs"] {
            let mut el = BytesStart::new(tag);
            if !italic {
                el.push_attribute(("w:val", "0"));
            }
            writer.write_event(Event::Empty(el)).map_err(|e| e.to_string())?;
        }
    }
    if let Some(color) = patch.color.as_deref() {
        let mut c = BytesStart::new("w:color");
        c.push_attribute(("w:val", color));
        writer.write_event(Event::Empty(c)).map_err(|e| e.to_string())?;
    }
    if let Some(pt) = patch.font_size {
        let half_pt = ((pt * 2.0).round() as u32).clamp(12, 192).to_string();
        let mut sz = BytesStart::new("w:sz");
        sz.push_attribute(("w:val", half_pt.as_str()));
        writer.write_event(Event::Empty(sz)).map_err(|e| e.to_string())?;
        let mut sz_cs = BytesStart::new("w:szCs");
        sz_cs.push_attribute(("w:val", half_pt.as_str()));
        writer.write_event(Event::Empty(sz_cs)).map_err(|e| e.to_string())?;
    }
    if let Some(underline) = patch.underline {
        let mut u = BytesStart::new("w:u");
        u.push_attribute(("w:val", if underline { "single" } else { "none" }));
        writer.write_event(Event::Empty(u)).map_err(|e| e.to_string())?;
    }

    writer
        .write_event(Event::End(BytesEnd::new("w:rPr")))
        .map_err(|e| e.to_string())?;
    Ok(())
}

fn write_jc_element(writer: &mut Writer<Cursor<Vec<u8>>>, jc: &str) -> Result<(), String> {
    let mut el = BytesStart::new("w:jc");
    el.push_attribute(("w:val", jc));
    writer.write_event(Event::Empty(el)).map_err(|e| e.to_string())
}

fn write_pstyle_element(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    style_id: &str,
) -> Result<(), String> {
    let mut el = BytesStart::new("w:pStyle");
    el.push_attribute(("w:val", style_id));
    writer.write_event(Event::Empty(el)).map_err(|e| e.to_string())
}

fn write_outline_lvl_element(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    heading_level: u8,
) -> Result<(), String> {
    if !(1..=3).contains(&heading_level) {
        return Ok(());
    }
    let val = (heading_level - 1).to_string();
    let mut el = BytesStart::new("w:outlineLvl");
    el.push_attribute(("w:val", val.as_str()));
    writer.write_event(Event::Empty(el)).map_err(|e| e.to_string())
}

fn write_ppr_pending_before_tail(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    frame: &mut PatchParaFrame,
    local: &[u8],
    heading_styles: &HeadingStyleIds,
) -> Result<(), String> {
    let Some(patch) = frame.patch.as_ref() else {
        return Ok(());
    };
    let before_jc = matches!(
        local,
        b"textDirection"
            | b"textAlignment"
            | b"textboxTightWrap"
            | b"outlineLvl"
            | b"divId"
            | b"cnfStyle"
            | b"rPr"
            | b"sectPr"
            | b"pPrChange"
    );
    if before_jc && !frame.ppr_written_align {
        if let Some(jc) = patch.align {
            write_jc_element(writer, jc)?;
            frame.ppr_written_align = true;
        }
    }
    let before_outline = matches!(
        local,
        b"divId" | b"cnfStyle" | b"rPr" | b"sectPr" | b"pPrChange"
    );
    if before_outline && !frame.ppr_written_outline {
        if let Some(lvl) = patch.heading_level {
            if heading_styles.needs_outline_fallback(lvl) {
                write_outline_lvl_element(writer, lvl)?;
                frame.ppr_written_outline = true;
            }
        }
    }
    Ok(())
}

fn ensure_ppr_before_child(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    frame: &mut PatchParaFrame,
    heading_styles: &HeadingStyleIds,
) -> Result<(), String> {
    if frame.has_ppr {
        return Ok(());
    }
    let Some(patch) = frame.patch.clone() else {
        return Ok(());
    };
    if !patch.has_ppr_edits(heading_styles) {
        return Ok(());
    }
    writer
        .write_event(Event::Start(BytesStart::new("w:pPr")))
        .map_err(|e| e.to_string())?;
    if let Some(lvl) = patch.heading_level {
        if let Some(style_id) = heading_styles.pstyle_for(lvl) {
            write_pstyle_element(writer, style_id)?;
        }
        frame.ppr_written_style = true;
    }
    if let Some(jc) = patch.align {
        write_jc_element(writer, jc)?;
        frame.ppr_written_align = true;
    }
    if let Some(lvl) = patch.heading_level {
        if heading_styles.needs_outline_fallback(lvl) {
            write_outline_lvl_element(writer, lvl)?;
            frame.ppr_written_outline = true;
        }
    }
    writer
        .write_event(Event::End(BytesEnd::new("w:pPr")))
        .map_err(|e| e.to_string())?;
    frame.has_ppr = true;
    Ok(())
}

fn write_inserted_paragraph(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    ins: &PatchTextData,
    heading_styles: &HeadingStyleIds,
) -> Result<(), String> {
    writer
        .write_event(Event::Start(BytesStart::new("w:p")))
        .map_err(|e| e.to_string())?;

    let mut effective = ins.clone();
    if let Some(lvl) = ins.heading_level {
        if (1..=3).contains(&lvl) && heading_styles.needs_outline_fallback(lvl) {
            if effective.bold.is_none() {
                effective.bold = Some(true);
            }
            if effective.font_size.is_none() {
                effective.font_size = Some(match lvl {
                    1 => 16.0,
                    2 => 14.0,
                    _ => 12.0,
                });
            }
        }
    }

    if effective.has_ppr_edits(heading_styles) {
        writer
            .write_event(Event::Start(BytesStart::new("w:pPr")))
            .map_err(|e| e.to_string())?;
        if let Some(lvl) = effective.heading_level {
            if let Some(style_id) = heading_styles.pstyle_for(lvl) {
                write_pstyle_element(writer, style_id)?;
            }
        }
        if let Some(jc) = effective.align {
            write_jc_element(writer, jc)?;
        }
        if let Some(lvl) = effective.heading_level {
            if heading_styles.needs_outline_fallback(lvl) {
                write_outline_lvl_element(writer, lvl)?;
            }
        }
        writer
            .write_event(Event::End(BytesEnd::new("w:pPr")))
            .map_err(|e| e.to_string())?;
    }

    write_new_text_run(writer, &effective, &None)?;
    writer
        .write_event(Event::End(BytesEnd::new("w:p")))
        .map_err(|e| e.to_string())?;
    Ok(())
}

fn write_inserted_paragraphs(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    inserts: &[PatchTextData],
    heading_styles: &HeadingStyleIds,
) -> Result<(), String> {
    for ins in inserts {
        write_inserted_paragraph(writer, ins, heading_styles)?;
    }
    Ok(())
}

fn scan_paragraph_safety(xml_bytes: &[u8]) -> Result<DocSafetyScan, String> {
    struct ScanPara {
        id: usize,
        tc_id: Option<usize>,
        nested_in_para: bool,
        has_nested_para: bool,
        has_sect_pr: bool,
        has_media: bool,
        ppr_depth: usize,
    }

    let mut reader = Reader::from_reader(xml_bytes);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut next_id = 0usize;
    let mut next_tc_id = 0usize;
    let mut tc_stack: Vec<usize> = Vec::new();
    let mut para_stack: Vec<ScanPara> = Vec::new();
    let mut paras: HashMap<usize, ParaSafety> = HashMap::new();
    let mut tc_para_counts: HashMap<usize, usize> = HashMap::new();
    let mut body_top_para_count = 0usize;
    let mut fallback_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    if local.as_ref() == b"Fallback" {
                        fallback_depth += 1;
                    }
                    buf.clear();
                    continue;
                }
                if local.as_ref() == b"Fallback" {
                    fallback_depth = 1;
                } else if is_word_elem(&e.name(), b"tc") {
                    let tc = next_tc_id;
                    next_tc_id += 1;
                    tc_stack.push(tc);
                } else if is_word_elem(&e.name(), b"p") {
                    if let Some(parent) = para_stack.last_mut() {
                        parent.has_nested_para = true;
                    }
                    let id = next_id;
                    next_id += 1;
                    let nested = !para_stack.is_empty();
                    let tc_id = if nested { None } else { tc_stack.last().copied() };
                    if !nested {
                        if let Some(tc) = tc_id {
                            *tc_para_counts.entry(tc).or_insert(0) += 1;
                        } else {
                            body_top_para_count += 1;
                        }
                    }
                    para_stack.push(ScanPara {
                        id,
                        tc_id,
                        nested_in_para: nested,
                        has_nested_para: false,
                        has_sect_pr: false,
                        has_media: false,
                        ppr_depth: 0,
                    });
                } else if let Some(top) = para_stack.last_mut() {
                    if top.ppr_depth > 0 {
                        if is_word_elem(&e.name(), b"sectPr") {
                            top.has_sect_pr = true;
                        }
                        top.ppr_depth += 1;
                    } else if is_word_elem(&e.name(), b"pPr") {
                        top.ppr_depth = 1;
                    } else if matches!(local.as_ref(), b"drawing" | b"pict" | b"object") {
                        top.has_media = true;
                    }
                }
            }
            Ok(Event::Empty(e)) => {
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    buf.clear();
                    continue;
                }
                if is_word_elem(&e.name(), b"p") {
                    if let Some(parent) = para_stack.last_mut() {
                        parent.has_nested_para = true;
                    }
                    let id = next_id;
                    next_id += 1;
                    let nested = !para_stack.is_empty();
                    let tc_id = if nested { None } else { tc_stack.last().copied() };
                    if !nested {
                        if let Some(tc) = tc_id {
                            *tc_para_counts.entry(tc).or_insert(0) += 1;
                        } else {
                            body_top_para_count += 1;
                        }
                    }
                    paras.insert(
                        id,
                        ParaSafety {
                            tc_id,
                            nested_in_para: nested,
                            has_nested_para: false,
                            has_sect_pr: false,
                            has_media: false,
                        },
                    );
                } else if let Some(top) = para_stack.last_mut() {
                    if top.ppr_depth > 0 && is_word_elem(&e.name(), b"sectPr") {
                        top.has_sect_pr = true;
                    } else if matches!(local.as_ref(), b"drawing" | b"pict" | b"object") {
                        top.has_media = true;
                    }
                }
            }
            Ok(Event::End(e)) => {
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    if local.as_ref() == b"Fallback" {
                        fallback_depth -= 1;
                    }
                } else if is_word_elem(&e.name(), b"p") {
                    if let Some(done) = para_stack.pop() {
                        paras.insert(
                            done.id,
                            ParaSafety {
                                tc_id: done.tc_id,
                                nested_in_para: done.nested_in_para,
                                has_nested_para: done.has_nested_para,
                                has_sect_pr: done.has_sect_pr,
                                has_media: done.has_media,
                            },
                        );
                    }
                } else if is_word_elem(&e.name(), b"tc") {
                    tc_stack.pop();
                } else if let Some(top) = para_stack.last_mut() {
                    if top.ppr_depth > 0 {
                        top.ppr_depth -= 1;
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(format!("扫描 document.xml 结构失败: {}", e)),
            _ => {}
        }
        buf.clear();
    }

    Ok(DocSafetyScan {
        paras,
        tc_para_counts,
        body_top_para_count,
    })
}

fn decide_physically_deleted(
    scan: &DocSafetyScan,
    updates: &HashMap<usize, PatchTextData>,
) -> (HashSet<usize>, usize) {
    let mut delete_ids: Vec<usize> = updates
        .iter()
        .filter(|(_, p)| p.delete)
        .map(|(&id, _)| id)
        .collect();
    delete_ids.sort_unstable();

    let mut tc_remaining = scan.tc_para_counts.clone();
    let total_body_inserts: usize = updates
        .iter()
        .filter(|(id, _)| {
            scan.paras
                .get(id)
                .map(|s| !s.nested_in_para && s.tc_id.is_none())
                .unwrap_or(false)
        })
        .map(|(_, p)| p.insert_after.len())
        .sum();
    let mut body_remaining = scan.body_top_para_count + total_body_inserts;

    let mut accepted = HashSet::new();
    let mut degraded = 0usize;

    for id in delete_ids {
        let Some(safety) = scan.paras.get(&id) else {
            degraded += 1;
            continue;
        };
        if safety.nested_in_para || safety.has_nested_para || safety.has_sect_pr || safety.has_media
        {
            degraded += 1;
            continue;
        }
        if let Some(tc_id) = safety.tc_id {
            let count = tc_remaining.entry(tc_id).or_insert(0);
            if *count > 1 {
                *count -= 1;
                accepted.insert(id);
            } else {
                degraded += 1;
            }
        } else if body_remaining > 1 {
            body_remaining -= 1;
            accepted.insert(id);
        } else {
            degraded += 1;
        }
    }

    (accepted, degraded)
}

fn write_new_text_run(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    patch: &PatchTextData,
    rpr: &Option<Vec<Event<'static>>>,
) -> Result<(), String> {
    writer
        .write_event(Event::Start(BytesStart::new("w:r")))
        .map_err(|e| e.to_string())?;
    write_rpr_with_overrides(writer, rpr, patch)?;
    let mut first = true;
    for line in patch.text.split('\n') {
        if !first {
            writer
                .write_event(Event::Empty(BytesStart::new("w:br")))
                .map_err(|e| e.to_string())?;
        }
        first = false;
        let mut first_tab = true;
        for segment in line.split('\t') {
            if !first_tab {
                writer
                    .write_event(Event::Empty(BytesStart::new("w:tab")))
                    .map_err(|e| e.to_string())?;
            }
            first_tab = false;
            if segment.is_empty() {
                continue;
            }
            let mut t_start = BytesStart::new("w:t");
            t_start.push_attribute(("xml:space", "preserve"));
            writer
                .write_event(Event::Start(t_start))
                .map_err(|e| e.to_string())?;
            writer
                .write_event(Event::Text(BytesText::new(segment)))
                .map_err(|e| e.to_string())?;
            writer
                .write_event(Event::End(BytesEnd::new("w:t")))
                .map_err(|e| e.to_string())?;
        }
    }
    writer
        .write_event(Event::End(BytesEnd::new("w:r")))
        .map_err(|e| e.to_string())?;
    Ok(())
}

/// Replay a preserved run; when `strip_text` is set, old w:t/tab/br nodes are
/// dropped so replaced wording does not survive next to an image.
fn replay_run(
    writer: &mut Writer<Cursor<Vec<u8>>>,
    capture: RunCapture,
    strip_text: bool,
) -> Result<(), String> {
    writer
        .write_event(Event::Start(capture.start))
        .map_err(|e| e.to_string())?;
    let mut skip_depth = 0usize;
    // Text inside a drawing/pict/object (e.g. a text box) is not the run's
    // own wording; stripping it would silently erase the text box when the
    // surrounding paragraph is edited. Only direct text nodes are stripped.
    let mut media_depth = 0usize;
    for ev in capture.events {
        let local = match &ev {
            Event::Start(e) | Event::Empty(e) => Some(e.name().local_name().as_ref().to_vec()),
            Event::End(e) => Some(e.name().local_name().as_ref().to_vec()),
            _ => None,
        };
        let is_media = matches!(local.as_deref(), Some(b"drawing" | b"pict" | b"object"));
        if strip_text && media_depth == 0 {
            match &ev {
                Event::Start(_) => {
                    if skip_depth > 0 {
                        skip_depth += 1;
                        continue;
                    }
                    if matches!(local.as_deref(), Some(b"t" | b"tab" | b"br" | b"cr")) {
                        skip_depth = 1;
                        continue;
                    }
                }
                Event::Empty(_) => {
                    if skip_depth > 0
                        || matches!(local.as_deref(), Some(b"t" | b"tab" | b"br" | b"cr"))
                    {
                        continue;
                    }
                }
                Event::End(_) => {
                    if skip_depth > 0 {
                        skip_depth -= 1;
                        continue;
                    }
                }
                Event::Text(_) if skip_depth > 0 => {
                    continue;
                }
                _ => {}
            }
        }
        match &ev {
            Event::Start(_) if is_media && skip_depth == 0 => media_depth += 1,
            Event::End(_) if is_media && media_depth > 0 => media_depth -= 1,
            _ => {}
        }
        writer.write_event(ev).map_err(|e| e.to_string())?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("w:r")))
        .map_err(|e| e.to_string())?;
    Ok(())
}

/// In-place XML patcher with a paragraph stack. Untouched paragraphs pass
/// through event-for-event; a patched paragraph keeps its <w:pPr>, the first
/// text run's <w:rPr>, and media runs (drawing/pict/object) with their old
/// text nodes stripped, while supporting safe paragraph insertion/deletion
/// and heading style switching.
#[allow(dead_code)] // kept for existing unit tests without custom styles.xml
fn patch_document_xml_bytes(
    xml_bytes: &[u8],
    updates: &HashMap<usize, PatchTextData>,
) -> Result<Vec<u8>, String> {
    patch_document_xml_bytes_with_styles(xml_bytes, updates, &HeadingStyleIds::default())
        .map(|o| o.xml)
}

fn patch_document_xml_bytes_with_styles(
    xml_bytes: &[u8],
    updates: &HashMap<usize, PatchTextData>,
    heading_styles: &HeadingStyleIds,
) -> Result<PatchXmlOutcome, String> {
    let scan = scan_paragraph_safety(xml_bytes)?;
    let (physically_deleted, degraded_deletes) = decide_physically_deleted(&scan, updates);

    let mut reader = Reader::from_reader(xml_bytes);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buf = Vec::new();

    let mut next_id = 0usize;
    struct ParaWithInserts {
        frame: PatchParaFrame,
        post_insert: Vec<PatchTextData>,
    }
    let mut para_stack: Vec<ParaWithInserts> = Vec::new();
    let mut capture: Option<RunCapture> = None;
    let mut fallback_depth = 0usize;
    let mut skip_para_depth = 0usize;
    let mut skip_para_id: Option<usize> = None;

    loop {
        let ev = reader.read_event_into(&mut buf);
        match ev {
            Ok(Event::Start(e)) => {
                if skip_para_depth > 0 {
                    skip_para_depth += 1;
                    buf.clear();
                    continue;
                }
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    if local.as_ref() == b"Fallback" {
                        fallback_depth += 1;
                    }
                    writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
                } else if local.as_ref() == b"Fallback" && capture.is_none() {
                    fallback_depth = 1;
                    writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
                } else if let Some(cap) = capture.as_mut() {
                    cap.depth += 1;
                    if is_word_elem(&e.name(), b"p") {
                        // Nested paragraph inside a captured run (text box).
                        if updates.contains_key(&next_id) {
                            return Err(
                                "该段落位于文本框/图形内部，安全改字暂不支持修改它，已中止保存（未改动原文件）。"
                                    .to_string(),
                            );
                        }
                        next_id += 1;
                        cap.has_media = true;
                    }
                    if local.as_ref() == b"rPr" && cap.depth == 2 {
                        cap.in_rpr = true;
                    }
                    if matches!(local.as_ref(), b"t" | b"tab" | b"br" | b"cr")
                        && cap.media_depth == 0
                    {
                        cap.has_text = true;
                    }
                    if matches!(local.as_ref(), b"drawing" | b"pict" | b"object") {
                        cap.has_media = true;
                        cap.media_depth += 1;
                    }
                    if cap.in_rpr {
                        cap.captured_rpr.push(Event::Start(e.clone().into_owned()));
                    }
                    cap.events.push(Event::Start(e.into_owned()));
                } else if is_word_elem(&e.name(), b"p") {
                    let id = next_id;
                    next_id += 1;
                    if physically_deleted.contains(&id) {
                        skip_para_depth = 1;
                        skip_para_id = Some(id);
                        buf.clear();
                        continue;
                    }
                    if para_stack.len() >= MAX_PARA_DEPTH {
                        return Err("文档段落嵌套过深，已中止保存".to_string());
                    }
                    if let Some(outer) = para_stack.last_mut() {
                        if outer.frame.patch.is_some() {
                            ensure_ppr_before_child(&mut writer, &mut outer.frame, heading_styles)?;
                        }
                    }
                    let (self_patch, post_insert) = match updates.get(&id) {
                        Some(raw) => {
                            if !para_stack.is_empty() && !raw.insert_after.is_empty() {
                                return Err(
                                    "暂不支持在嵌套容器段落后直接插入段落，已中止保存（未改动原文件）。"
                                        .to_string(),
                                );
                            }
                            let inserts = raw.insert_after.clone();
                            let active_patch = if raw.preserve_self && !raw.delete {
                                None
                            } else {
                                let mut eff = raw.clone();
                                if eff.delete {
                                    eff.text.clear();
                                }
                                Some(eff)
                            };
                            (active_patch, inserts)
                        }
                        None => (None, Vec::new()),
                    };
                    para_stack.push(ParaWithInserts {
                        frame: PatchParaFrame {
                            id,
                            patch: self_patch,
                            written: false,
                            first_text_rpr: None,
                            has_ppr: false,
                            ppr_depth: 0,
                            ppr_skip_depth: 0,
                            ppr_written_style: false,
                            ppr_written_align: false,
                            ppr_written_outline: false,
                        },
                        post_insert,
                    });
                    writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
                } else if para_stack
                    .last()
                    .map(|p| p.frame.ppr_depth > 0)
                    .unwrap_or(false)
                {
                    let frame = &mut para_stack.last_mut().expect("frame checked").frame;
                    if frame.ppr_skip_depth > 0 {
                        frame.ppr_skip_depth += 1;
                    } else if frame.ppr_depth == 1
                        && ((is_word_elem(&e.name(), b"jc")
                            && frame.patch.as_ref().and_then(|p| p.align).is_some())
                            || ((is_word_elem(&e.name(), b"pStyle")
                                || is_word_elem(&e.name(), b"outlineLvl"))
                                && frame
                                    .patch
                                    .as_ref()
                                    .and_then(|p| p.heading_level)
                                    .is_some()))
                    {
                        frame.ppr_skip_depth = 1;
                    } else {
                        if frame.ppr_depth == 1 {
                            write_ppr_pending_before_tail(
                                &mut writer,
                                frame,
                                local.as_ref(),
                                heading_styles,
                            )?;
                        }
                        frame.ppr_depth += 1;
                        writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
                    }
                } else if is_word_elem(&e.name(), b"pPr")
                    && para_stack
                        .last()
                        .map(|p| p.frame.patch.is_some() && !p.frame.has_ppr)
                        .unwrap_or(false)
                {
                    let frame = &mut para_stack.last_mut().expect("frame checked").frame;
                    frame.has_ppr = true;
                    frame.ppr_depth = 1;
                    writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
                    if let Some(lvl) = frame.patch.as_ref().and_then(|p| p.heading_level) {
                        if let Some(style_id) = heading_styles.pstyle_for(lvl) {
                            write_pstyle_element(&mut writer, style_id)?;
                        }
                        frame.ppr_written_style = true;
                    }
                } else if is_word_elem(&e.name(), b"r")
                    && para_stack
                        .last()
                        .map(|p| p.frame.patch.is_some())
                        .unwrap_or(false)
                {
                    if let Some(entry) = para_stack.last_mut() {
                        ensure_ppr_before_child(&mut writer, &mut entry.frame, heading_styles)?;
                    }
                    capture = Some(RunCapture {
                        depth: 1,
                        start: e.into_owned(),
                        events: Vec::new(),
                        has_text: false,
                        has_media: false,
                        in_rpr: false,
                        captured_rpr: Vec::new(),
                        media_depth: 0,
                    });
                } else {
                    if let Some(entry) = para_stack.last_mut() {
                        if entry.frame.patch.is_some() {
                            ensure_ppr_before_child(&mut writer, &mut entry.frame, heading_styles)?;
                        }
                    }
                    writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
                }
            }
            Ok(Event::Empty(e)) => {
                if skip_para_depth > 0 {
                    buf.clear();
                    continue;
                }
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
                } else if let Some(cap) = capture.as_mut() {
                    if matches!(local.as_ref(), b"tab" | b"br" | b"cr") && cap.media_depth == 0 {
                        cap.has_text = true;
                    }
                    if matches!(local.as_ref(), b"drawing" | b"pict" | b"object") {
                        cap.has_media = true;
                    }
                    if cap.in_rpr {
                        cap.captured_rpr.push(Event::Empty(e.clone().into_owned()));
                    }
                    cap.events.push(Event::Empty(e.into_owned()));
                } else if para_stack
                    .last()
                    .map(|p| p.frame.ppr_depth > 0)
                    .unwrap_or(false)
                {
                    let frame = &mut para_stack.last_mut().expect("frame checked").frame;
                    if frame.ppr_skip_depth > 0 {
                        // skip child empty inside stripped element
                    } else if frame.ppr_depth == 1
                        && ((is_word_elem(&e.name(), b"jc")
                            && frame.patch.as_ref().and_then(|p| p.align).is_some())
                            || ((is_word_elem(&e.name(), b"pStyle")
                                || is_word_elem(&e.name(), b"outlineLvl"))
                                && frame
                                    .patch
                                    .as_ref()
                                    .and_then(|p| p.heading_level)
                                    .is_some()))
                    {
                        // strip existing tag; new value emitted at canonical slot
                    } else {
                        if frame.ppr_depth == 1 {
                            write_ppr_pending_before_tail(
                                &mut writer,
                                frame,
                                local.as_ref(),
                                heading_styles,
                            )?;
                        }
                        writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
                    }
                } else if is_word_elem(&e.name(), b"pPr")
                    && para_stack
                        .last()
                        .map(|p| p.frame.patch.is_some() && !p.frame.has_ppr)
                        .unwrap_or(false)
                {
                    let frame = &mut para_stack.last_mut().expect("frame checked").frame;
                    if frame
                        .patch
                        .as_ref()
                        .map(|p| p.has_ppr_edits(heading_styles))
                        .unwrap_or(false)
                    {
                        ensure_ppr_before_child(&mut writer, frame, heading_styles)?;
                    } else {
                        frame.has_ppr = true;
                        writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
                    }
                } else if is_word_elem(&e.name(), b"p") {
                    let id = next_id;
                    next_id += 1;
                    if physically_deleted.contains(&id) {
                        if let Some(patch) = updates.get(&id) {
                            if para_stack.is_empty() && !patch.insert_after.is_empty() {
                                write_inserted_paragraphs(
                                    &mut writer,
                                    &patch.insert_after,
                                    heading_styles,
                                )?;
                            }
                        }
                    } else if let Some(raw_patch) = updates.get(&id) {
                        if !para_stack.is_empty() && !raw_patch.insert_after.is_empty() {
                            return Err(
                                "暂不支持在嵌套容器段落后直接插入段落，已中止保存（未改动原文件）。"
                                    .to_string(),
                            );
                        }
                        if raw_patch.preserve_self && !raw_patch.delete {
                            writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
                        } else {
                            let mut patch = raw_patch.clone();
                            if patch.delete {
                                patch.text.clear();
                            }
                            writer
                                .write_event(Event::Start(BytesStart::new("w:p")))
                                .map_err(|e| e.to_string())?;
                            if patch.has_ppr_edits(heading_styles) {
                                writer
                                    .write_event(Event::Start(BytesStart::new("w:pPr")))
                                    .map_err(|e| e.to_string())?;
                                if let Some(lvl) = patch.heading_level {
                                    if let Some(style_id) = heading_styles.pstyle_for(lvl) {
                                        write_pstyle_element(&mut writer, style_id)?;
                                    }
                                }
                                if let Some(jc) = patch.align {
                                    write_jc_element(&mut writer, jc)?;
                                }
                                if let Some(lvl) = patch.heading_level {
                                    if heading_styles.needs_outline_fallback(lvl) {
                                        write_outline_lvl_element(&mut writer, lvl)?;
                                    }
                                }
                                writer
                                    .write_event(Event::End(BytesEnd::new("w:pPr")))
                                    .map_err(|e| e.to_string())?;
                            }
                            write_new_text_run(&mut writer, &patch, &None)?;
                            writer
                                .write_event(Event::End(BytesEnd::new("w:p")))
                                .map_err(|e| e.to_string())?;
                        }
                        if para_stack.is_empty() && !raw_patch.insert_after.is_empty() {
                            write_inserted_paragraphs(
                                &mut writer,
                                &raw_patch.insert_after,
                                heading_styles,
                            )?;
                        }
                    } else {
                        writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
                    }
                } else {
                    if let Some(entry) = para_stack.last_mut() {
                        if entry.frame.patch.is_some() {
                            ensure_ppr_before_child(&mut writer, &mut entry.frame, heading_styles)?;
                        }
                    }
                    writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
                }
            }
            Ok(Event::Text(e)) => {
                if skip_para_depth > 0 {
                    buf.clear();
                    continue;
                }
                if let Some(cap) = capture.as_mut() {
                    if cap.in_rpr {
                        cap.captured_rpr.push(Event::Text(e.clone().into_owned()));
                    }
                    cap.events.push(Event::Text(e.into_owned()));
                } else if para_stack
                    .last()
                    .map(|p| p.frame.ppr_skip_depth > 0)
                    .unwrap_or(false)
                {
                    // skip text inside stripped <w:pPr> child
                } else {
                    writer.write_event(Event::Text(e)).map_err(|e| e.to_string())?;
                }
            }
            Ok(Event::End(e)) => {
                if skip_para_depth > 0 {
                    skip_para_depth -= 1;
                    if skip_para_depth == 0 {
                        if let Some(del_id) = skip_para_id.take() {
                            if let Some(patch) = updates.get(&del_id) {
                                if para_stack.is_empty() && !patch.insert_after.is_empty() {
                                    write_inserted_paragraphs(
                                        &mut writer,
                                        &patch.insert_after,
                                        heading_styles,
                                    )?;
                                }
                            }
                        }
                    }
                    buf.clear();
                    continue;
                }
                let local = e.name().local_name();
                if fallback_depth > 0 {
                    if local.as_ref() == b"Fallback" {
                        fallback_depth -= 1;
                    }
                    writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
                } else if capture.is_some() {
                    let cap = capture.as_mut().expect("capture checked");
                    if matches!(local.as_ref(), b"drawing" | b"pict" | b"object")
                        && cap.media_depth > 0
                    {
                        cap.media_depth -= 1;
                    }
                    if cap.in_rpr {
                        cap.captured_rpr.push(Event::End(e.clone().into_owned()));
                        if local.as_ref() == b"rPr" && cap.depth == 2 {
                            cap.in_rpr = false;
                        }
                    }
                    cap.depth -= 1;
                    if cap.depth == 0 {
                        let cap = capture.take().expect("capture checked");
                        let frame = &mut para_stack
                            .last_mut()
                            .ok_or_else(|| "document.xml 结构异常：段落外出现 run".to_string())?
                            .frame;
                        if cap.has_text
                            && frame.first_text_rpr.is_none()
                            && !cap.captured_rpr.is_empty()
                        {
                            frame.first_text_rpr = Some(cap.captured_rpr.clone());
                        }
                        if cap.has_media {
                            replay_run(&mut writer, cap, true)?;
                        } else if cap.has_text {
                            if !frame.written {
                                if let Some(patch) = frame.patch.clone() {
                                    let rpr = frame.first_text_rpr.clone();
                                    write_new_text_run(&mut writer, &patch, &rpr)?;
                                    frame.written = true;
                                }
                            }
                            // Drop remaining old text runs.
                        } else {
                            replay_run(&mut writer, cap, false)?;
                        }
                    } else {
                        cap.events.push(Event::End(e.into_owned()));
                    }
                } else if para_stack
                    .last()
                    .map(|p| p.frame.ppr_depth > 0)
                    .unwrap_or(false)
                {
                    let frame = &mut para_stack.last_mut().expect("frame checked").frame;
                    if frame.ppr_skip_depth > 0 {
                        frame.ppr_skip_depth -= 1;
                    } else {
                        if frame.ppr_depth == 1 {
                            write_ppr_pending_before_tail(
                                &mut writer,
                                frame,
                                b"pPrChange",
                                heading_styles,
                            )?;
                        }
                        frame.ppr_depth -= 1;
                        writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
                    }
                } else if is_word_elem(&e.name(), b"p") {
                    let popped = para_stack.pop();
                    if let Some(mut entry) = popped {
                        if let Some(patch) = entry.frame.patch.clone() {
                            if !entry.frame.written {
                                ensure_ppr_before_child(
                                    &mut writer,
                                    &mut entry.frame,
                                    heading_styles,
                                )?;
                                write_new_text_run(
                                    &mut writer,
                                    &patch,
                                    &entry.frame.first_text_rpr,
                                )?;
                            }
                        }
                        writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
                        if para_stack.is_empty() && !entry.post_insert.is_empty() {
                            write_inserted_paragraphs(
                                &mut writer,
                                &entry.post_insert,
                                heading_styles,
                            )?;
                        }
                    } else {
                        writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
                    }
                } else {
                    writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
                }
            }
            Ok(Event::Eof) => break,
            Ok(other) => {
                if skip_para_depth > 0 {
                    buf.clear();
                    continue;
                }
                if let Some(cap) = capture.as_mut() {
                    cap.events.push(other.into_owned());
                } else {
                    writer.write_event(other).map_err(|e| e.to_string())?;
                }
            }
            Err(e) => return Err(format!("重写 document.xml 失败: {}", e)),
        }
        buf.clear();
    }

    Ok(PatchXmlOutcome {
        xml: writer.into_inner().into_inner(),
        physically_deleted,
        degraded_deletes,
    })
}

fn attr_value(e: &BytesStart, name: &[u8]) -> Option<String> {
for attr in e.attributes().flatten() {
if attr.key.local_name().as_ref() == name {
return Some(String::from_utf8_lossy(&attr.value).into_owned());
}
}
None
}

/// Filter a.rels part: strip macro relationships and dangerous external
/// relationships (attached templates / OLE / packages can pull remote code
/// or content). Ordinary external hyperlinks/images are kept but reported.
fn filter_rels_xml(
xml: &[u8],
warnings: &mut Vec<String>,
) -> Result<(Vec<u8>, HashSet<String>), String> {
let mut reader = Reader::from_reader(xml);
reader.config_mut().trim_text(false);
let mut writer = Writer::new(Cursor::new(Vec::new()));
let mut buf = Vec::new();
let mut skip_depth = 0usize;
let mut warned_external = false;
let mut stripped_ids: HashSet<String> = HashSet::new();

let decide = |e: &BytesStart,
warnings: &mut Vec<String>,
warned: &mut bool,
stripped: &mut HashSet<String>|
-> bool {
if e.name().local_name().as_ref()!= b"Relationship" {
return false;
}
let target = attr_value(e, b"Target").unwrap_or_default().to_ascii_lowercase();
let rel_type = attr_value(e, b"Type").unwrap_or_default().to_ascii_lowercase();
let external = attr_value(e, b"TargetMode")
.map(|v| v.eq_ignore_ascii_case("External"))
.unwrap_or(false);
let strip = if target.contains("vbaproject") || target.contains("vbadata") {
warnings.push("保存时已移除宏（VBA）部件及其引用。".to_string());
true
} else if rel_type.contains("digital-signature")
|| target.contains("_xmlsignatures")
{
warnings.push("保存时已移除原数字签名（修改后签名必然失效）。".to_string());
true
} else {
false
};
if strip {
if let Some(id) = attr_value(e, b"Id") {
stripped.insert(id);
}
return true;
}
if external
&& (rel_type.contains("attachedtemplate")
|| rel_type.contains("oleobject")
|| rel_type.contains("/package")
|| rel_type.contains("activex")
|| rel_type.contains("/control"))
{
warnings.push("保存时已移除指向外部模板/对象的引用（安全原因）。".to_string());
if let Some(id) = attr_value(e, b"Id") {
stripped.insert(id);
}
return true;
}
if external &&!*warned {
*warned = true;
warnings.push("该文档包含外部链接（超链接或外部图片），已保留；打开链接前请确认来源。".to_string());
}
false
};

loop {
match reader.read_event_into(&mut buf) {
Ok(Event::Start(e)) => {
if skip_depth > 0 {
skip_depth += 1;
} else if decide(&e, warnings, &mut warned_external, &mut stripped_ids) {
skip_depth = 1;
} else {
writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
}
}
Ok(Event::Empty(e)) => {
if skip_depth == 0 &&!decide(&e, warnings, &mut warned_external, &mut stripped_ids) {
writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
}
}
Ok(Event::End(e)) => {
if skip_depth > 0 {
skip_depth -= 1;
} else {
writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
}
}
Ok(Event::Eof) => break,
Ok(other) => {
if skip_depth == 0 {
writer.write_event(other).map_err(|e| e.to_string())?;
}
}
Err(e) => return Err(format!("处理文档关系文件失败: {}", e)),
}
buf.clear();
}
Ok((writer.into_inner().into_inner(), stripped_ids))
}

/// Remove elements that reference a stripped relationship id (r:id /
/// r:embed / r:link), e.g. <w:attachedTemplate> in settings.xml or
/// <o:OLEObject> in document.xml. Leaving them behind produces a package
/// with dangling relationship references that Word may refuse/repair.
fn strip_dangling_rel_refs(xml: &[u8], stripped: &HashSet<String>) -> Result<Vec<u8>, String> {
if stripped.is_empty() {
return Ok(xml.to_vec());
}
let mut reader = Reader::from_reader(xml);
reader.config_mut().trim_text(false);
let mut writer = Writer::new(Cursor::new(Vec::new()));
let mut buf = Vec::new();
let mut skip_depth = 0usize;
let references_stripped = |e: &BytesStart| -> bool {
e.attributes().flatten().any(|attr| {
matches!(attr.key.local_name().as_ref(), b"id" | b"embed" | b"link")
&& stripped.contains(&String::from_utf8_lossy(&attr.value).into_owned())
})
};
loop {
match reader.read_event_into(&mut buf) {
Ok(Event::Start(e)) => {
if skip_depth > 0 {
skip_depth += 1;
} else if references_stripped(&e) {
skip_depth = 1;
} else {
writer.write_event(Event::Start(e)).map_err(|e| e.to_string())?;
}
}
Ok(Event::Empty(e)) => {
if skip_depth == 0 && !references_stripped(&e) {
writer.write_event(Event::Empty(e)).map_err(|e| e.to_string())?;
}
}
Ok(Event::End(e)) => {
if skip_depth > 0 {
skip_depth -= 1;
} else {
writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
}
}
Ok(Event::Eof) => break,
Ok(other) => {
if skip_depth == 0 {
writer.write_event(other).map_err(|e| e.to_string())?;
}
}
Err(e) => return Err(format!("清理失效引用失败: {}", e)),
}
buf.clear();
}
Ok(writer.into_inner().into_inner())
}

/// Map a .rels part name to the part it describes:
/// word/_rels/document.xml.rels -> word/document.xml, _rels/.rels -> "".
fn rels_source_part(rels_name: &str) -> String {
if rels_name == "_rels/.rels" {
return String::new();
}
match rels_name.split_once("/_rels/") {
Some((dir, file)) => format!("{}/{}", dir, file.trim_end_matches(".rels")),
None => String::new(),
}
}

/// Filter [Content_Types].xml: drop macro overrides and downgrade a
/// macro-enabled main-document content type to the plain document type.
fn filter_content_types_xml(xml: &[u8]) -> Result<Vec<u8>, String> {
let mut reader = Reader::from_reader(xml);
reader.config_mut().trim_text(false);
let mut writer = Writer::new(Cursor::new(Vec::new()));
let mut buf = Vec::new();
let mut skip_depth = 0usize;

let is_macro_override = |e: &BytesStart| -> bool {
let part = attr_value(e, b"PartName").unwrap_or_default().to_ascii_lowercase();
part.contains("vbaproject")
|| part.contains("vbadata")
|| part.contains("_xmlsignatures")
};
let rewrite = |e: BytesStart| -> BytesStart<'static> {
let mut out = BytesStart::new(String::from_utf8_lossy(e.name().as_ref()).into_owned());
for attr in e.attributes().flatten() {
let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
let mut value = String::from_utf8_lossy(&attr.value).into_owned();
if value.contains("macroEnabled") {
value = value
.replace(
"application/vnd.ms-word.document.macroEnabled.main+xml",
"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
)
.replace(
"application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
);
}
out.push_attribute((key.as_str(), value.as_str()));
}
out
};

loop {
match reader.read_event_into(&mut buf) {
Ok(Event::Start(e)) => {
if skip_depth > 0 {
skip_depth += 1;
} else if is_macro_override(&e) {
skip_depth = 1;
} else {
writer
.write_event(Event::Start(rewrite(e)))
.map_err(|e| e.to_string())?;
}
}
Ok(Event::Empty(e)) => {
if skip_depth == 0 &&!is_macro_override(&e) {
writer
.write_event(Event::Empty(rewrite(e)))
.map_err(|e| e.to_string())?;
}
}
Ok(Event::End(e)) => {
if skip_depth > 0 {
skip_depth -= 1;
} else {
writer.write_event(Event::End(e)).map_err(|e| e.to_string())?;
}
}
Ok(Event::Eof) => break,
Ok(other) => {
if skip_depth == 0 {
writer.write_event(other).map_err(|e| e.to_string())?;
}
}
Err(e) => return Err(format!("处理 [Content_Types].xml 失败: {}", e)),
}
buf.clear();
}
Ok(writer.into_inner().into_inner())
}

fn load_docx_as_word_data(
docx_path: &Path,
display_path: &Path,
source_format: &str,
mode: &str,
notice: Option<String>,
working_docx_path: Option<String>,
extra_warnings: Vec<String>,
) -> Result<WordDocumentData, String> {
check_existing_file(docx_path, MAX_FILE_BYTES)?;
let entries = validate_zip_package(docx_path)?;
let names: Vec<String> = entries.iter().map(|e| e.name.clone()).collect();
if!names.iter().any(|n| n == "[Content_Types].xml")
||!names.iter().any(|n| n == "word/document.xml")
{
return Err("该文件不是有效的.docx 文档（缺少必需部件）".to_string());
}
// The preview payload is base64 over IPC and stays resident per tab;
/// cap it so a 100 MB document does not pin ~133 MB per open tab. The
/// safe-edit blocks and saving keep working without a preview.
const MAX_PREVIEW_BYTES: u64 = 32 * 1024 * 1024;
let file_len = check_existing_file(docx_path, MAX_FILE_BYTES)?;
let raw_bytes = if file_len <= MAX_PREVIEW_BYTES {
Some(read_limited(
File::open(docx_path).map_err(|e| format!("读取.docx 失败: {}", e))?,
MAX_PREVIEW_BYTES,
".docx 文件",
)?)
} else {
None
};
let xml_bytes = read_document_xml(docx_path)?;
let style_outline = read_styles_xml_optional(docx_path)
    .map(|b| parse_styles_outline_map(&b))
    .unwrap_or_default();
let parsed = parse_blocks_from_document_xml_with_styles(&xml_bytes, &style_outline)?;
let mut warnings = unsupported_part_warnings(&names);
warnings.extend(parsed.warnings);
warnings.extend(extra_warnings);
if raw_bytes.is_none() {
warnings.push(
"该文档较大，已跳过分页预览以节省内存；仍可在安全改字模式查看、修改与保存。".to_string(),
);
}
dedup_warnings(&mut warnings);

Ok(WordDocumentData {
path: Some(display_path.to_string_lossy().into_owned()),
file_name: extract_file_name(display_path),
source_format: source_format.to_string(),
mode: mode.to_string(),
notice,
docx_base64: raw_bytes.as_deref().map(|b| BASE64.encode(b)),
blocks: parsed.blocks,
working_docx_path,
file_modified_ms: file_modified_ms(display_path),
warnings,
})
}

fn file_url(path: &Path) -> String {
let raw = path.to_string_lossy().replace('\\', "/");
let mut out = String::from("file://");
if!raw.starts_with('/') {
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

/// Write a throwaway LibreOffice profile with macro security at the highest
/// level, so converting an untrusted.doc cannot run its macros.
fn prepare_libreoffice_profile(dir: &Path) -> Result<PathBuf, String> {
let profile = dir.join("lo-profile");
let user = profile.join("user");
fs::create_dir_all(&user).map_err(|e| format!("创建转换配置目录失败: {}", e))?;
let xcu = r#"<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableActiveContent" oor:op="fuse"><value>true</value></prop></item>
</oor:items>
"#;
fs::write(user.join("registrymodifications.xcu"), xcu)
.map_err(|e| format!("写入转换安全配置失败: {}", e))?;
Ok(profile)
}

/// Convert.doc ->.docx inside a fresh private directory with macros
/// disabled (LibreOffice profile, then Word/WPS COM with
/// AutomationSecurity=ForceDisable). Returns (converted, failure notes).
fn try_convert_doc_to_docx(doc_path: &Path) -> (Option<PathBuf>, Vec<String>) {
cleanup_stale_temp_dirs("liteoffice-doc");
let mut notes: Vec<String> = Vec::new();
let work_dir = match create_private_temp_dir("liteoffice-doc") {
Ok(d) => d,
Err(e) => return (None, vec![e]),
};
let out_file = work_dir.join("converted.docx");

// 1. LibreOffice (absolute paths only, isolated macro-disabled profile).
for bin in soffice_candidates() {
if!bin.is_file() {
continue;
}
let profile = match prepare_libreoffice_profile(&work_dir) {
Ok(p) => p,
Err(e) => {
notes.push(e);
break;
}
};
let mut cmd = Command::new(&bin);
cmd.arg(format!("-env:UserInstallation={}", file_url(&profile)))
.args([
"--headless",
"--norestore",
"--nologo",
"--convert-to",
"docx",
"--outdir",
])
.arg(&work_dir)
.arg(doc_path);
#[cfg(target_os = "windows")]
cmd.creation_flags(CREATE_NO_WINDOW);
match run_with_timeout(cmd, CONVERT_TIMEOUT) {
Ok(output) if output.success => {
let stem = doc_path.file_stem().and_then(|s| s.to_str()).unwrap_or("");
let expected = work_dir.join(format!("{}.docx", stem));
if expected.is_file() && expected!= out_file {
let _ = fs::rename(&expected, &out_file);
}
if !out_file.is_file() {
// LibreOffice may sanitise unusual file stems; accept the single
// .docx it produced in the private work dir, whatever its name.
if let Ok(entries) = fs::read_dir(&work_dir) {
for entry in entries.flatten() {
let candidate = entry.path();
if candidate.extension().map(|e| e == "docx").unwrap_or(false)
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
break; // one installed LibreOffice is enough to try
}

// 2. Microsoft Word / WPS COM on Windows, macros force-disabled.
#[cfg(target_os = "windows")]
{
let ps_exe = powershell_path();
if ps_exe.is_file() {
let src = doc_path.to_string_lossy().replace('\'', "''");
let dst = out_file.to_string_lossy().replace('\'', "''");
// AutomationSecurity 3 = msoAutomationSecurityForceDisable;
// UpdateLinksAtOpen off so fields cannot pull remote content.
let ps = format!(
"$ErrorActionPreference='Stop'; \
$app=$null; \
foreach($prog_id in @('Word.Application','KWPS.Application','Wps.Application')) {{ \
try {{ $existing = [System.Runtime.InteropServices.Marshal]::GetActiveObject($prog_id); \
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($existing); continue }} catch {{}} \
try {{ $app = New-Object -ComObject $prog_id; break}} catch {{}} \
}} \
if ($null -eq $app) {{ exit 2}} \
try {{ \
$app.Visible = $false; \
try {{ $app.AutomationSecurity = 3}} catch {{}} \
try {{ $app.DisplayAlerts = 0}} catch {{}} \
try {{ $app.Options.UpdateLinksAtOpen = $false}} catch {{}} \
try {{ $app.WordBasic.DisableAutoMacros(1)}} catch {{}} \
$doc = $app.Documents.Open('{src}', $false, $true, $false); \
try {{ $doc.SaveAs2('{dst}', 16)}} finally {{ $doc.Close($false)}} \
}} finally {{ \
try {{ $app.Quit()}} catch {{}} \
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) \
}}",
src = src,
dst = dst
);
let mut cmd = Command::new(&ps_exe);
cmd.args(["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", &ps])
.creation_flags(CREATE_NO_WINDOW);
match run_with_timeout(cmd, CONVERT_TIMEOUT) {
Ok(output) if output.success && out_file.is_file() => {
return (Some(out_file), notes);
}
Ok(output) => {
let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
notes.push(if stderr.is_empty() {
format!("Word/WPS 转换失败（退出码 {:?}）", output.code)
} else {
format!("Word/WPS 转换失败: {}", stderr)
});
}
Err(e) => notes.push(format!("Word/WPS {}", e)),
}
}
}

let _ = fs::remove_dir_all(&work_dir);
(None, notes)
}

/// Pure-Rust OLE2/CFB fallback extractor (Word Piece Table).
fn extract_doc_text_cfb(doc_path: &Path) -> Result<Vec<DocxBlock>, String> {
let file = File::open(doc_path).map_err(|e| format!("打开.doc 文件失败: {}", e))?;
let mut comp =
cfb::CompoundFile::open(file).map_err(|e| format!("无效的旧版.doc (OLE2) 文件: {}", e))?;

let word_doc = {
let stream = comp
.open_stream("WordDocument")
.map_err(|_| "该.doc 文件缺少 WordDocument 流".to_string())?;
read_limited(stream, MAX_FILE_BYTES, "WordDocument 流")?
};

if word_doc.len() >= 0x000C {
let fib_flags = u16::from_le_bytes([word_doc[0x000A], word_doc[0x000B]]);
// fEncrypted (0x0100) / fObfuscated (0x8000): refuse instead of
// extracting garbage from an encrypted document.
if fib_flags & 0x8100 != 0 {
return Err("该 .doc 文件已加密，LiteOffice 无法打开加密文档。".to_string());
}
}
let mut extracted = String::new();
if word_doc.len() >= 0x01AA {
let flags = u16::from_le_bytes([word_doc[0x000A], word_doc[0x000B]]);
let table_name = if (flags & 0x0200)!= 0 { "1Table"} else { "0Table"};
let fc_clx = u32::from_le_bytes([
word_doc[0x01A2],
word_doc[0x01A3],
word_doc[0x01A4],
word_doc[0x01A5],
]) as usize;
let lcb_clx = u32::from_le_bytes([
word_doc[0x01A6],
word_doc[0x01A7],
word_doc[0x01A8],
word_doc[0x01A9],
]) as usize;

if lcb_clx > 0 {
if let Ok(tbl_stream) = comp.open_stream(table_name) {
if let Ok(tbl_bytes) = read_limited(tbl_stream, MAX_FILE_BYTES, "表格流") {
if let Some(end) = fc_clx.checked_add(lcb_clx) {
if end <= tbl_bytes.len() {
extracted = parse_clx_piece_table(&tbl_bytes[fc_clx..end], &word_doc);
}
}
}
}
}
}

if extracted.trim().is_empty() {
extracted = fallback_scan_utf16(&word_doc);
}

let blocks: Vec<DocxBlock> = extracted
.split(['\r', '\n', '\x07'])
.map(|s| s.replace('\u{000b}', " ").trim_end().to_string())
.filter(|s|!s.trim().is_empty())
.take(MAX_BLOCKS)
.enumerate()
.map(|(id, text)| DocxBlock {
id,
kind: "paragraph".to_string(),
table_index: None,
row_index: None,
col_index: None,
text: text.chars().take(MAX_BLOCK_TEXT_CHARS).collect(),
style_hint: None,
outline_level: None,
})
.collect();

if blocks.is_empty() {
return Err("未能从该.doc 文件中提取到可读文本内容（可能是加密或纯图片文档）。".to_string());
}
Ok(blocks)
}

fn parse_clx_piece_table(clx: &[u8], word_doc: &[u8]) -> String {
let mut pos = 0usize;
while pos < clx.len() && clx[pos] == 0x01 {
if pos + 3 > clx.len() {
return String::new();
}
let cb_grpprl = u16::from_le_bytes([clx[pos + 1], clx[pos + 2]]) as usize;
match pos.checked_add(3 + cb_grpprl) {
Some(next) => pos = next,
None => return String::new(),
}
}
if pos + 5 > clx.len() || clx[pos]!= 0x02 {
return String::new();
}
let lcb = u32::from_le_bytes([clx[pos + 1], clx[pos + 2], clx[pos + 3], clx[pos + 4]]) as usize;
pos += 5;
if lcb < 12 || pos.checked_add(lcb).is_none_or(|end| end > clx.len()) {
return String::new();
}
let pcdt = &clx[pos..pos + lcb];
let n = (lcb - 4) / 12;
let cp_end = match (n + 1).checked_mul(4) {
Some(v) => v,
None => return String::new(),
};
if cp_end.checked_add(n * 8).is_none_or(|end| end > pcdt.len()) {
return String::new();
}

let mut out = String::new();
for i in 0..n {
if out.chars().count() > MAX_BLOCKS * 1024 {
break;
}
let cp_start =
u32::from_le_bytes([pcdt[i * 4], pcdt[i * 4 + 1], pcdt[i * 4 + 2], pcdt[i * 4 + 3]])
as usize;
let cp_next = u32::from_le_bytes([
pcdt[(i + 1) * 4],
pcdt[(i + 1) * 4 + 1],
pcdt[(i + 1) * 4 + 2],
pcdt[(i + 1) * 4 + 3],
]) as usize;
if cp_next <= cp_start {
continue;
}
let char_count = cp_next - cp_start;
let pcd_off = cp_end + i * 8;
let fc_raw = u32::from_le_bytes([
pcdt[pcd_off + 2],
pcdt[pcd_off + 3],
pcdt[pcd_off + 4],
pcdt[pcd_off + 5],
]);
let compressed = (fc_raw & 0x4000_0000)!= 0;
let fc = (fc_raw & 0x3FFF_FFFF) as usize;

if compressed {
let start = fc / 2;
let end = start.saturating_add(char_count).min(word_doc.len());
if start < end {
for &b in &word_doc[start..end] {
let ch = b as char;
if ch == '\r' || ch == '\n' || ch == '\t' || ch == '\x07' ||!ch.is_control() {
out.push(ch);
}
}
}
} else {
let byte_len = match char_count.checked_mul(2) {
Some(v) => v,
None => continue,
};
let end = fc.saturating_add(byte_len).min(word_doc.len());
if fc + 1 < end {
let u16s: Vec<u16> = word_doc[fc..end]
.as_chunks::<2>()
.0
.iter()
.map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
.collect();
for ch in std::char::decode_utf16(u16s).filter_map(|r| r.ok()) {
if ch == '\r' || ch == '\n' || ch == '\t' || ch == '\x07' ||!ch.is_control() {
out.push(ch);
}
}
}
}
}
out
}

fn fallback_scan_utf16(bytes: &[u8]) -> String {
let mut best_chunks = Vec::new();
let mut cur = String::new();
let mut i = 0x200usize.min(bytes.len());
while i + 1 < bytes.len() {
let code = u16::from_le_bytes([bytes[i], bytes[i + 1]]);
i += 2;
if let Some(ch) = char::from_u32(code as u32) {
let is_cjk = ('\u{4E00}'..='\u{9FFF}').contains(&ch);
let is_punct = "，。！？；：“”‘’（）《》、·—-.,!?;:()[]/\\ ".contains(ch);
if ch.is_ascii_alphanumeric() || is_cjk || is_punct || ch == '\r' || ch == '\n' {
cur.push(ch);
continue;
}
}
if cur.trim().chars().count() >= 4 {
best_chunks.push(cur.trim().to_string());
}
cur.clear();
}
if cur.trim().chars().count() >= 4 {
best_chunks.push(cur.trim().to_string());
}
best_chunks.join("\n")
}

fn open_word_inner(path: String) -> Result<WordDocumentData, String> {
let path = validate_path_with_ext(&path, &["docx", "doc"])?;
check_existing_file(&path, MAX_FILE_BYTES)?;
match extension_of(&path).as_str() {
"docx" => load_docx_as_word_data(
&path,
&path,
"docx",
"docx_native",
None,
Some(path.to_string_lossy().into_owned()),
Vec::new(),
),
"doc" => {
let (converted, notes) = try_convert_doc_to_docx(&path);
if let Some(converted_path) = converted {
let mut warnings = notes;
warnings.push("转换时已禁用宏与外部链接更新。".to_string());
return load_docx_as_word_data(
&converted_path,
&path,
"doc",
"doc_converted",
Some(
"已通过本机 Office 转换引擎加载.doc（宏已禁用）；修改保存时将另存为.docx。"
.to_string(),
),
Some(converted_path.to_string_lossy().into_owned()),
warnings,
);
}
let blocks = extract_doc_text_cfb(&path)?;
let mut notice = "本机未检测到可用的 Word/LibreOffice 转换引擎，已使用内置引擎提取.doc 文本（可查看、编辑、打印与另存为.docx；图片与复杂排版无法还原）。".to_string();
if!notes.is_empty() {
notice.push_str(&format!("转换尝试结果：{}。", notes.join("；")));
}
Ok(WordDocumentData {
path: Some(path.to_string_lossy().into_owned()),
file_name: extract_file_name(&path),
source_format: "doc".to_string(),
mode: "doc_fallback".to_string(),
notice: Some(notice),
docx_base64: None,
blocks,
working_docx_path: None,
file_modified_ms: file_modified_ms(&path),
warnings: notes,
})
}
other => Err(format!("不支持的文档格式:.{}", other)),
}
}

#[tauri::command]
pub async fn open_word(path: String) -> Result<WordDocumentData, String> {
run_blocking(move || open_word_inner(path)).await
}

fn is_macro_part(name: &str) -> bool {
let lower = name.to_ascii_lowercase();
lower.contains("vbaproject") || lower.contains("vbadata")
}

fn is_signature_part(name: &str) -> bool {
name.to_ascii_lowercase().starts_with("_xmlsignatures/")
}

/// Normalise CRLF/CR to LF: a raw CR inside <w:t> is normalised to LF by
/// XML parsers on re-read, which would fail the post-patch verification
/// and abort the save.
fn normalize_newlines(text: &str) -> String {
text.replace("\r\n", "\n").replace('\r', "\n")
}

#[allow(clippy::too_many_arguments)]
fn build_validated_patch_fields(
    text: &str,
    font_family: &Option<String>,
    font_size: Option<f64>,
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<bool>,
    color: &Option<String>,
    align: &Option<String>,
    heading_level: Option<u8>,
    delete: bool,
    preserve_self: bool,
    insert_after: Vec<PatchTextData>,
    label: &str,
    removed_controls: &mut usize,
) -> Result<PatchTextData, String> {
    if text.chars().count() > MAX_BLOCK_TEXT_CHARS {
        return Err(format!("{} 文本过长", label));
    }
    if let Some(lvl) = heading_level {
        if lvl > 3 {
            return Err("标题级别仅支持 正文(0) 或 标题 1-3".to_string());
        }
    }
    let ff = match font_family {
        Some(f) => {
            let trimmed = f.trim();
            if trimmed.chars().count() > 128 {
                return Err("字体名称过长".to_string());
            }
            if trimmed.is_empty() {
                None
            } else {
                Some(sanitize_xml_text(trimmed).0)
            }
        }
        None => None,
    };
    let fsize = match font_size {
        Some(sz) if sz.is_finite() && (6.0..=96.0).contains(&sz) => Some(sz),
        Some(_) => return Err("字号范围应在 6-96pt 之间".to_string()),
        None => None,
    };
    let col = match color {
        Some(c) if !c.trim().is_empty() => Some(normalize_hex_rgb(c)?),
        _ => None,
    };
    let al = match align {
        Some(a) if !a.trim().is_empty() => Some(normalize_ooxml_align(a)?),
        _ => None,
    };
    let (clean, removed) = sanitize_xml_text(&normalize_newlines(text));
    *removed_controls += removed;
    Ok(PatchTextData {
        text: clean,
        font_family: ff,
        font_size: fsize,
        bold,
        italic,
        underline,
        color: col,
        align: al,
        heading_level,
        delete,
        preserve_self,
        insert_after,
    })
}

fn patch_docx_blocks_inner(req: PatchDocxRequest) -> Result<WordDocumentData, String> {
let src_path = validate_path_with_ext(&req.source_docx_path, &["docx"])?;
let target_path = validate_path_with_ext(&req.target_path, &["docx"])?;
check_existing_file(&src_path, MAX_FILE_BYTES)?;
check_not_externally_modified(&target_path, req.expected_modified_ms, req.force_overwrite)?;

if req.updates.len() > MAX_BLOCKS {
return Err("修改段落数量超过上限".to_string());
}
const MAX_INSERTED_BLOCKS: usize = 2000;
let total_inserts: usize = req.updates.iter().map(|u| u.insert_after.len()).sum();
if total_inserts > MAX_INSERTED_BLOCKS {
return Err("单次新增段落数量超过上限".to_string());
}
// Validate the source package and every update id *before* writing.
let entries = validate_zip_package(&src_path)?;
let names: HashSet<&str> = entries.iter().map(|e| e.name.as_str()).collect();
if!names.contains("[Content_Types].xml") ||!names.contains("word/document.xml") {
return Err("源文件不是有效的.docx 文档，已中止保存（未改动原文件）".to_string());
}
let source_xml = read_document_xml(&src_path)?;
let source_blocks = parse_blocks_from_document_xml(&source_xml)?.blocks;
let source_text_map: HashMap<usize, &str> = source_blocks
    .iter()
    .map(|b| (b.id, b.text.as_str()))
    .collect();
let heading_styles =
    parse_heading_style_ids(read_styles_xml_optional(&src_path).as_deref());

let mut update_map: HashMap<usize, PatchTextData> = HashMap::new();
let mut removed_controls = 0usize;
for update in &req.updates {
    let Some(&orig_text) = source_text_map.get(&update.id) else {
        return Err(format!(
            "段落编号 {} 不存在（文档共 {} 段），已中止保存（未改动原文件）",
            update.id,
            source_blocks.len()
        ));
    };
    let mut parsed_inserts = Vec::with_capacity(update.insert_after.len());
    for (idx, ins) in update.insert_after.iter().enumerate() {
        parsed_inserts.push(build_validated_patch_fields(
            &ins.text,
            &ins.font_family,
            ins.font_size,
            ins.bold,
            ins.italic,
            ins.underline,
            &ins.color,
            &ins.align,
            ins.heading_level,
            false,
            false,
            Vec::new(),
            &format!("新增段落 {}.{}", update.id + 1, idx + 1),
            &mut removed_controls,
        )?);
    }
    let label = format!("段落 {}", update.id + 1);
    let mut data = build_validated_patch_fields(
        &update.text,
        &update.font_family,
        update.font_size,
        update.bold,
        update.italic,
        update.underline,
        &update.color,
        &update.align,
        update.heading_level,
        update.delete,
        false,
        parsed_inserts,
        &label,
        &mut removed_controls,
    )?;
    data.preserve_self = !data.delete
        && data.text == orig_text
        && data.font_family.is_none()
        && data.font_size.is_none()
        && data.bold.is_none()
        && data.italic.is_none()
        && data.underline.is_none()
        && data.color.is_none()
        && data.align.is_none()
        && data.heading_level.is_none();

    if update_map.insert(update.id, data).is_some() {
        return Err(format!("段落编号 {} 重复提交", update.id));
    }
}

let mut warnings: Vec<String> = Vec::new();
if removed_controls > 0 {
warnings.push(format!(
"已移除 {} 个无法写入文档的控制字符。",
removed_controls
));
}

// First pass over the .rels parts: which relationship ids will be
// stripped, per source part, so referencing elements can be removed too.
let mut stripped_by_part: HashMap<String, HashSet<String>> = HashMap::new();
{
let src_file = File::open(&src_path).map_err(|e| format!("打开源.docx 失败: {}", e))?;
let mut archive =
ZipArchive::new(src_file).map_err(|e| format!("读取源.docx 失败: {}", e))?;
for i in 0..archive.len() {
let mut entry = archive
.by_index(i)
.map_err(|e| format!("读取压缩条目失败: {}", e))?;
let entry_name = entry.name().to_string();
if entry_name.to_ascii_lowercase().ends_with(".rels") {
let data = read_limited(&mut entry, MAX_XML_BYTES, &entry_name)?;
let mut rel_warnings = Vec::new();
let (_, stripped) = filter_rels_xml(&data, &mut rel_warnings)?;
if !stripped.is_empty() {
stripped_by_part.insert(rels_source_part(&entry_name), stripped);
}
}
}
}

let (mut tmp_guard, tmp_file) = TempFileGuard::create_next_to(&target_path, "docx")?;
let mut physically_deleted = HashSet::new();
let mut degraded_deletes = 0usize;
{
let src_file = File::open(&src_path).map_err(|e| format!("打开源.docx 失败: {}", e))?;
let mut archive =
ZipArchive::new(src_file).map_err(|e| format!("读取源.docx 失败: {}", e))?;
let mut zip_out = ZipWriter::new(tmp_file);

for i in 0..archive.len() {
let mut entry = archive
.by_index(i)
.map_err(|e| format!("读取压缩条目失败: {}", e))?;
let entry_name = entry.name().to_string();
if is_macro_part(&entry_name) {
warnings.push("保存时已移除宏（VBA）部件。".to_string());
continue;
}
if is_signature_part(&entry_name) {
warnings.push("保存时已移除原数字签名（修改后签名必然失效）。".to_string());
continue;
}
let method = match entry.compression() {
CompressionMethod::Stored => CompressionMethod::Stored,
_ => CompressionMethod::Deflated,
};
let options = SimpleFileOptions::default().compression_method(method);
let data = read_limited(&mut entry, MAX_ZIP_ENTRY_BYTES, &entry_name)?;
let lower = entry_name.to_ascii_lowercase();
let out_data = if entry_name == "word/document.xml" {
let outcome = patch_document_xml_bytes_with_styles(&data, &update_map, &heading_styles)?;
physically_deleted = outcome.physically_deleted;
degraded_deletes = outcome.degraded_deletes;
match stripped_by_part.get(&entry_name) {
Some(stripped) => strip_dangling_rel_refs(&outcome.xml, stripped)?,
None => outcome.xml,
}
} else if lower.ends_with(".rels") {
filter_rels_xml(&data, &mut warnings)?.0
} else if entry_name == "[Content_Types].xml" {
filter_content_types_xml(&data)?
} else if lower.ends_with(".xml") {
match stripped_by_part.get(&entry_name) {
Some(stripped) => strip_dangling_rel_refs(&data, stripped)?,
None => data,
}
} else {
data
};
zip_out
.start_file(&entry_name, options)
.map_err(|e| e.to_string())?;
zip_out.write_all(&out_data).map_err(|e| e.to_string())?;
}
let finished = zip_out.finish().map_err(|e| e.to_string())?;
finished.sync_all().map_err(|e| format!("同步临时文档失败: {}", e))?;
}

if degraded_deletes > 0 {
warnings.push(format!(
"有 {} 处受保护段落（含图片、分节符或表格唯一段落）仅清空了文字，未删除段落结构以防损坏文档。",
degraded_deletes
));
}

// Verify the patched package before it replaces anything.
validate_zip_package(&tmp_guard.path)
.map_err(|e| format!("保存前校验失败，已中止（未改动原文件）: {}", e))?;
let patched_xml = read_document_xml(&tmp_guard.path)?;
let patched_blocks = parse_blocks_from_document_xml(&patched_xml)?.blocks;

let mut expected_texts: Vec<String> = Vec::with_capacity(source_blocks.len() + total_inserts);
for src in &source_blocks {
    if !physically_deleted.contains(&src.id) {
        if let Some(patch) = update_map.get(&src.id) {
            if patch.delete {
                expected_texts.push(String::new());
            } else {
                expected_texts.push(patch.text.clone());
            }
        } else {
            expected_texts.push(src.text.clone());
        }
    }
    if let Some(patch) = update_map.get(&src.id) {
        for ins in &patch.insert_after {
            expected_texts.push(ins.text.clone());
        }
    }
}
let expected_capped = expected_texts.len().min(MAX_BLOCKS);
if patched_blocks.len() != expected_capped {
    return Err("保存前校验发现段落增删数量不一致，已中止保存（未改动原文件）".to_string());
}
for (idx, (actual, expected)) in patched_blocks
    .iter()
    .zip(expected_texts.iter().take(MAX_BLOCKS))
    .enumerate()
{
    if actual.text != *expected {
        return Err(format!(
            "保存前校验发现第 {} 段修改未正确写入，已中止保存（未改动原文件）",
            idx + 1
        ));
    }
}

if let Some(w) = atomic_replace(&tmp_guard.path, &target_path)? {
warnings.push(w);
}
tmp_guard.disarm();
dedup_warnings(&mut warnings);
load_docx_as_word_data(
&target_path,
&target_path,
"docx",
"docx_native",
None,
Some(target_path.to_string_lossy().into_owned()),
warnings,
)
}

#[tauri::command]
pub async fn patch_docx_blocks(req: PatchDocxRequest) -> Result<WordDocumentData, String> {
run_blocking(move || patch_docx_blocks_inner(req)).await
}

fn xml_escape(s: &str) -> String {
let (clean, _) = sanitize_xml_text(&normalize_newlines(s));
clean
.replace('&', "&amp;")
.replace('<', "&lt;")
.replace('>', "&gt;")
.replace('"', "&quot;")
}

fn build_minimal_docx(
target_path: &Path,
title: Option<&str>,
blocks: &[CreateDocxBlock],
) -> Result<Vec<String>, String> {
let (mut tmp_guard, tmp_file) = TempFileGuard::create_next_to(target_path, "docx")?;
let mut zip = ZipWriter::new(tmp_file);
let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

let content_types = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"#;

let rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#;

let doc_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;

let styles = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:style w:type="paragraph" w:default="1" w:styleId="Normal">
<w:name w:val="Normal"/>
<w:rPr>
<w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei"/>
<w:sz w:val="22"/>
<w:szCs w:val="22"/>
</w:rPr>
<w:pPr>
<w:spacing w:after="120" w:line="300" w:lineRule="auto"/>
</w:pPr>
</w:style>
<w:style w:type="paragraph" w:styleId="Heading1">
<w:name w:val="heading 1"/>
<w:basedOn w:val="Normal"/>
<w:rPr>
<w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei"/>
<w:b/>
<w:sz w:val="34"/>
<w:szCs w:val="34"/>
<w:color w:val="0F172A"/>
</w:rPr>
<w:pPr>
<w:outlineLvl w:val="0"/>
<w:spacing w:before="200" w:after="140"/>
</w:pPr>
</w:style>
<w:style w:type="paragraph" w:styleId="Heading2">
<w:name w:val="heading 2"/>
<w:basedOn w:val="Normal"/>
<w:rPr>
<w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei"/>
<w:b/>
<w:sz w:val="28"/>
<w:szCs w:val="28"/>
<w:color w:val="0F172A"/>
</w:rPr>
<w:pPr>
<w:outlineLvl w:val="1"/>
<w:spacing w:before="160" w:after="100"/>
</w:pPr>
</w:style>
<w:style w:type="paragraph" w:styleId="Heading3">
<w:name w:val="heading 3"/>
<w:basedOn w:val="Normal"/>
<w:rPr>
<w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei"/>
<w:b/>
<w:sz w:val="24"/>
<w:szCs w:val="24"/>
<w:color w:val="1E293B"/>
</w:rPr>
<w:pPr>
<w:outlineLvl w:val="2"/>
<w:spacing w:before="120" w:after="80"/>
</w:pPr>
</w:style>
</w:styles>"#;

let mut body = String::new();
if let Some(t) = title {
if!t.trim().is_empty() {
body.push_str(&format!(
r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p>"#,
xml_escape(t)
));
}
}
for block in blocks {
let h_lvl = block
    .heading_level
    .filter(|&lvl| (1..=3).contains(&lvl))
    .or(if block.is_heading { Some(1) } else { None });
let align_val = block
    .align
    .as_deref()
    .map(str::trim)
    .filter(|s| !s.is_empty())
    .and_then(|s| normalize_ooxml_align(s).ok());
let style_xml = match (h_lvl, align_val) {
    (Some(lvl), Some(jc)) => format!(
        r#"<w:pPr><w:pStyle w:val="Heading{}"/><w:jc w:val="{}"/></w:pPr>"#,
        lvl, jc
    ),
    (Some(lvl), None) => format!(r#"<w:pPr><w:pStyle w:val="Heading{}"/></w:pPr>"#, lvl),
    (None, Some(jc)) => format!(r#"<w:pPr><w:jc w:val="{}"/></w:pPr>"#, jc),
    (None, None) => String::new(),
};
let mut rpr_xml = String::new();
let clean_ff = block
    .font_family
    .as_deref()
    .map(str::trim)
    .filter(|s| !s.is_empty())
    .map(xml_escape);
let valid_sz = block
    .font_size
    .filter(|sz| sz.is_finite() && (6.0..=96.0).contains(sz));
let valid_color = block
    .color
    .as_deref()
    .map(str::trim)
    .filter(|s| !s.is_empty())
    .and_then(|s| normalize_hex_rgb(s).ok());
let has_rpr = clean_ff.is_some()
    || valid_sz.is_some()
    || block.bold.is_some()
    || block.italic.is_some()
    || block.underline.is_some()
    || valid_color.is_some();
if has_rpr {
    rpr_xml.push_str("<w:rPr>");
    if let Some(ref ff) = clean_ff {
        rpr_xml.push_str(&format!(
            r#"<w:rFonts w:ascii="{0}" w:eastAsia="{0}" w:hAnsi="{0}"/>"#,
            ff
        ));
    }
    if let Some(bold) = block.bold {
        if bold {
            rpr_xml.push_str("<w:b/><w:bCs/>");
        } else {
            rpr_xml.push_str(r#"<w:b w:val="0"/><w:bCs w:val="0"/>"#);
        }
    }
    if let Some(italic) = block.italic {
        if italic {
            rpr_xml.push_str("<w:i/><w:iCs/>");
        } else {
            rpr_xml.push_str(r#"<w:i w:val="0"/><w:iCs w:val="0"/>"#);
        }
    }
    if let Some(ref c) = valid_color {
        rpr_xml.push_str(&format!(r#"<w:color w:val="{}"/>"#, c));
    }
    if let Some(sz) = valid_sz {
        let half_pt = ((sz * 2.0).round() as u32).clamp(12, 192);
        rpr_xml.push_str(&format!(
            r#"<w:sz w:val="{0}"/><w:szCs w:val="{0}"/>"#,
            half_pt
        ));
    }
    if let Some(underline) = block.underline {
        rpr_xml.push_str(&format!(
            r#"<w:u w:val="{}"/>"#,
            if underline { "single" } else { "none" }
        ));
    }
    rpr_xml.push_str("</w:rPr>");
}
let mut runs = String::new();
for (i, line) in block.text.split('\n').enumerate() {
if i > 0 {
runs.push_str("<w:br/>");
}
for (j, segment) in line.split('\t').enumerate() {
if j > 0 {
runs.push_str("<w:tab/>");
}
if!segment.is_empty() {
runs.push_str(&format!(
r#"<w:t xml:space="preserve">{}</w:t>"#,
xml_escape(segment)
));
}
}
}
body.push_str(&format!("<w:p>{}<w:r>{}{}</w:r></w:p>", style_xml, rpr_xml, runs));
}
if body.is_empty() {
body.push_str(r#"<w:p><w:r><w:t></w:t></w:r></w:p>"#);
}

let document_xml = format!(
r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>{}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1200" w:right="1250" w:bottom="1200" w:left="1250" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body>
</w:document>"#,
body
);

for (name, content) in [
("[Content_Types].xml", content_types),
("_rels/.rels", rels),
("word/_rels/document.xml.rels", doc_rels),
("word/styles.xml", styles),
("word/document.xml", &document_xml),
] {
zip.start_file(name, opts).map_err(|e| e.to_string())?;
zip.write_all(content.as_bytes()).map_err(|e| e.to_string())?;
}
let finished = zip.finish().map_err(|e| e.to_string())?;
finished.sync_all().map_err(|e| format!("同步临时文档失败: {}", e))?;
drop(finished);

validate_zip_package(&tmp_guard.path)
.map_err(|e| format!("生成文档校验失败，已中止保存: {}", e))?;
let warnings = atomic_replace(&tmp_guard.path, target_path)?
.map(|w| vec![w])
.unwrap_or_default();
tmp_guard.disarm();
Ok(warnings)
}

fn create_docx_inner(req: CreateDocxRequest) -> Result<WordDocumentData, String> {
let target = validate_path_with_ext(&req.target_path, &["docx"])?;
check_not_externally_modified(&target, req.expected_modified_ms, req.force_overwrite)?;
if req.blocks.len() > MAX_BLOCKS {
return Err("段落数量超过上限".to_string());
}
if req
.title
.as_deref()
.map(|t| t.chars().count() > MAX_BLOCK_TEXT_CHARS)
.unwrap_or(false)
{
return Err("标题文本过长".to_string());
}
for block in &req.blocks {
if block.text.chars().count() > MAX_BLOCK_TEXT_CHARS {
return Err("段落文本过长".to_string());
}
if block.font_family.as_deref().map(|s| s.chars().count() > 128).unwrap_or(false) {
return Err("字体名称过长".to_string());
}
if block.font_size.is_some_and(|sz| !sz.is_finite() || !(6.0..=96.0).contains(&sz)) {
return Err("字号范围应在 6-96pt 之间".to_string());
}
if block.color.as_deref().map(str::trim).is_some_and(|c| !c.is_empty() && normalize_hex_rgb(c).is_err()) {
return Err("文字颜色格式应为 #RRGGBB".to_string());
}
if block.align.as_deref().map(str::trim).is_some_and(|a| !a.is_empty() && normalize_ooxml_align(a).is_err()) {
return Err("不支持的段落对齐方式".to_string());
}
}
let warnings = build_minimal_docx(&target, req.title.as_deref(), &req.blocks)?;
load_docx_as_word_data(
&target,
&target,
"docx",
"docx_native",
None,
Some(target.to_string_lossy().into_owned()),
warnings,
)
}

#[tauri::command]
pub async fn create_docx(req: CreateDocxRequest) -> Result<WordDocumentData, String> {
run_blocking(move || create_docx_inner(req)).await
}

#[cfg(test)]
mod tests {
use super::*;
use crate::commands::common::unique_test_dir;
use crate::models::{CreateDocxBlock, InsertDocxBlock, PatchBlockUpdate};

#[test]
fn docx_patch_preserves_drawing_node_and_style() {
let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
<w:p>
<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
<w:r><w:rPr><w:b/></w:rPr><w:t>旧标题</w:t></w:r>
<w:r><w:drawing><w:inline/></w:drawing><w:t>图旁旧字</w:t></w:r>
<w:r><w:t>后缀</w:t></w:r>
</w:p>
<w:p>
<w:r><w:t>未修改段落</w:t></w:r>
</w:p>
</w:body>
</w:document>"#;

let mut map = HashMap::new();
map.insert(
    0usize,
    PatchTextData {
        text: "新通知标题".to_string(),
        ..Default::default()
    },
);
let patched = patch_document_xml_bytes(xml.as_bytes(), &map).expect("patch xml");
let out = String::from_utf8(patched).expect("utf8");

assert!(out.contains("新通知标题"));
assert!(!out.contains("旧标题"));
assert!(!out.contains("图旁旧字"), "media run old text must be stripped");
assert!(!out.contains("后缀"));
assert!(out.contains("未修改段落"));
assert!(out.contains("<w:drawing>"));
assert!(out.contains("Heading1"));
}

#[test]
fn nested_paragraph_ids_are_consistent() {
// Text-box style nesting: outer p contains a nested p.
let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
<w:p><w:r><w:t>外层</w:t></w:r><w:r><w:drawing><w:p><w:r><w:t>内层</w:t></w:r></w:p></w:drawing></w:r></w:p>
<w:p><w:r><w:t>第二段</w:t></w:r></w:p>
</w:body></w:document>"#;
let parsed = parse_blocks_from_document_xml(xml.as_bytes()).expect("parse");
let texts: Vec<&str> = parsed.blocks.iter().map(|b| b.text.as_str()).collect();
assert_eq!(texts, vec!["外层", "内层", "第二段"]);
assert_eq!(
parsed.blocks.iter().map(|b| b.id).collect::<Vec<_>>(),
vec![0, 1, 2]
);

let mut map = HashMap::new();
map.insert(
    2usize,
    PatchTextData {
        text: "改后第二段".to_string(),
        ..Default::default()
    },
);
let patched = patch_document_xml_bytes(xml.as_bytes(), &map).expect("patch");
let reparsed = parse_blocks_from_document_xml(&patched).expect("reparse");
assert_eq!(reparsed.blocks[2].text, "改后第二段");
assert_eq!(reparsed.blocks[0].text, "外层");
}

#[test]
fn docx_create_and_roundtrip_patch() {
let tmp_dir = unique_test_dir("docx");
let path = tmp_dir.join("notice.docx");
let path_str = path.to_string_lossy().into_owned();

let created = create_docx_inner(CreateDocxRequest {
target_path: path_str.clone(),
title: Some("放假通知".to_string()),
blocks: vec![CreateDocxBlock {
text: "各位同事，本周五提前下班。".to_string(),
is_heading: false,
heading_level: None,
font_family: None,
font_size: None,
bold: None,
italic: None,
underline: None,
color: None,
align: None,
}],
expected_modified_ms: None,
force_overwrite: false,
})
.expect("create docx");

assert_eq!(created.blocks.len(), 2);
assert_eq!(created.blocks[0].text, "放假通知");

let updated = patch_docx_blocks_inner(PatchDocxRequest {
source_docx_path: path_str.clone(),
target_path: path_str.clone(),
updates: vec![PatchBlockUpdate {
id: 1,
text: "各位同事，本周五16:00提前下班。\u{0}".to_string(),
..Default::default()
}],
expected_modified_ms: None,
force_overwrite: false,
})
.expect("patch docx");
assert_eq!(updated.blocks[1].text, "各位同事，本周五16:00提前下班。");

// Invalid update id must abort without touching the file.
let before = fs::read(&path).unwrap();
let err = patch_docx_blocks_inner(PatchDocxRequest {
source_docx_path: path_str.clone(),
target_path: path_str.clone(),
updates: vec![PatchBlockUpdate {
id: 999,
text: "x".to_string(),
..Default::default()
}],
expected_modified_ms: None,
force_overwrite: false,
})
.unwrap_err();
assert!(err.contains("不存在"), "{}", err);
assert_eq!(fs::read(&path).unwrap(), before);
let _ = fs::remove_dir_all(&tmp_dir);
}

#[test]
fn drawingml_paragraphs_are_not_body_blocks() {
let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>
<w:p><w:r><w:t>正文</w:t></w:r><w:r><w:drawing><a:p><a:r><a:t>图形文字</a:t></a:r></a:p></w:drawing></w:r></w:p>
<w:p><w:r><w:t>第二段</w:t></w:r></w:p>
</w:body></w:document>"#;
let parsed = parse_blocks_from_document_xml(xml.as_bytes()).expect("parse");
let texts: Vec<&str> = parsed.blocks.iter().map(|b| b.text.as_str()).collect();
assert_eq!(texts, vec!["正文", "第二段"]);
let mut map = HashMap::new();
map.insert(
    0usize,
    PatchTextData {
        text: "新正文".to_string(),
        ..Default::default()
    },
);
let patched = patch_document_xml_bytes(xml.as_bytes(), &map).expect("patch");
let out = String::from_utf8(patched).unwrap();
assert!(out.contains("新正文"));
assert!(out.contains("图形文字"), "text-box text must survive: {}", out);
}

#[test]
fn dangling_rel_refs_are_stripped() {
let xml = br#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:attachedTemplate r:id="rId9"/><w:zoom w:percent="100"/></w:settings>"#;
let mut stripped = HashSet::new();
stripped.insert("rId9".to_string());
let out = strip_dangling_rel_refs(xml, &stripped).expect("strip");
let text = String::from_utf8(out).unwrap();
assert!(!text.contains("attachedTemplate"), "{}", text);
assert!(text.contains("zoom"));
}

#[test]
fn rels_filter_strips_macro_and_attached_template() {
let xml = br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="https://evil.example/t.dotm" TargetMode="External"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
</Relationships>"#;
let mut warnings = Vec::new();
let (out, stripped) = filter_rels_xml(xml, &mut warnings).expect("filter");
assert!(stripped.contains("rId1") && stripped.contains("rId2"));
let text = String::from_utf8(out).unwrap();
assert!(!text.contains("vbaProject"));
assert!(!text.contains("evil.example"));
assert!(text.contains("example.com"));
assert!(!warnings.is_empty());
}

#[test]
fn docx_outline_levels_resolve_styles_and_based_on() {
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CustomH2">
    <w:name w:val="Custom Subheading"/>
    <w:basedOn w:val="2"/>
  </w:style>
</w:styles>"#;

    let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
  <w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>第一章 总览</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="CustomH2"/></w:pPr><w:r><w:t>1.1 架构</w:t></w:r></w:p>
  <w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>1.1.1 细节</w:t></w:r></w:p>
  <w:p><w:r><w:t>普通正文</w:t></w:r></w:p>
</w:body>
</w:document>"#;

    let map = parse_styles_outline_map(styles_xml);
    let parsed = parse_blocks_from_document_xml_with_styles(doc_xml.as_bytes(), &map).expect("parse");
    let levels: Vec<Option<u8>> = parsed.blocks.iter().map(|b| b.outline_level).collect();
    assert_eq!(levels, vec![Some(1), Some(2), Some(3), None]);
}

#[test]
fn docx_patch_updates_font_family_and_size_while_preserving_media() {
    let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
<w:p>
  <w:r><w:rPr><w:b/><w:rFonts w:ascii="Arial" w:eastAsia="黑体"/><w:sz w:val="24"/></w:rPr><w:t>旧文本</w:t></w:r>
  <w:r><w:drawing><w:inline/></w:drawing></w:r>
</w:p>
</w:body>
</w:document>"#;
    let mut map = HashMap::new();
    map.insert(
        0usize,
        PatchTextData {
            text: "已换字体正文".to_string(),
            font_family: Some("宋体".to_string()),
            font_size: Some(14.5),
            ..Default::default()
        },
    );
    let patched = patch_document_xml_bytes(xml.as_bytes(), &map).expect("patch font");
    let out = String::from_utf8(patched).unwrap();
    assert!(out.contains("已换字体正文"));
    assert!(out.contains("<w:b/>"), "bold must survive: {}", out);
    assert!(out.contains(r#"w:eastAsia="宋体""#), "font override missing: {}", out);
    assert!(out.contains(r#"w:val="29""#), "14.5pt = 29 half-pt missing: {}", out);
    assert!(!out.contains(r#"w:eastAsia="黑体""#), "old font should be replaced: {}", out);
    assert!(out.contains("<w:drawing>"), "media run must survive: {}", out);
}

#[test]
fn docx_patch_updates_rich_formatting_and_align_while_preserving_media() {
    let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
<w:p>
  <w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="left"/><w:spacing w:after="120"/></w:pPr>
  <w:r><w:rPr><w:color w:val="111111"/></w:rPr><w:t>旧标题</w:t></w:r>
  <w:r><w:drawing><w:inline/></w:drawing></w:r>
</w:p>
<w:p>
  <w:r><w:t>无pPr正文</w:t></w:r>
</w:p>
</w:body>
</w:document>"#;
    let mut map = HashMap::new();
    map.insert(
        0usize,
        PatchTextData {
            text: "富格式标题".to_string(),
            font_family: Some("微软雅黑".to_string()),
            font_size: Some(18.0),
            bold: Some(true),
            italic: Some(true),
            underline: Some(true),
            color: Some("DC2626".to_string()),
            align: Some("center"),
            ..Default::default()
        },
    );
    map.insert(
        1usize,
        PatchTextData {
            text: "居中正文".to_string(),
            bold: Some(false),
            align: Some("both"),
            ..Default::default()
        },
    );
    let patched = patch_document_xml_bytes(xml.as_bytes(), &map).expect("patch rich");
    let out = String::from_utf8(patched).unwrap();
    assert!(out.contains(r#"<w:pStyle w:val="Heading1"/>"#), "pStyle must survive: {}", out);
    assert!(out.contains(r#"<w:spacing w:after="120"/>"#), "spacing must survive: {}", out);
    assert!(out.contains(r#"<w:jc w:val="center"/>"#), "center align missing: {}", out);
    assert!(!out.contains(r#"<w:jc w:val="left"/>"#), "old align should be stripped: {}", out);
    assert!(out.contains("<w:b/><w:bCs/>"), "bold missing: {}", out);
    assert!(out.contains("<w:i/><w:iCs/>"), "italic missing: {}", out);
    assert!(out.contains(r#"<w:u w:val="single"/>"#), "underline missing: {}", out);
    assert!(out.contains(r#"<w:color w:val="DC2626"/>"#), "color missing: {}", out);
    assert!(!out.contains(r#"<w:color w:val="111111"/>"#), "old color should be replaced: {}", out);
    assert!(out.contains("<w:drawing>"), "media must survive: {}", out);
    assert!(out.contains(r#"<w:pPr><w:jc w:val="both"/></w:pPr>"#), "justify pPr missing: {}", out);
    assert!(out.contains(r#"<w:b w:val="0"/>"#), "explicit unbold missing: {}", out);
}

#[test]
fn docx_create_supports_rich_formatting_and_heading_levels() {
    let tmp_dir = unique_test_dir("docx_rich_create");
    let path = tmp_dir.join("rich.docx");
    let path_str = path.to_string_lossy().into_owned();

    let created = create_docx_inner(CreateDocxRequest {
        target_path: path_str,
        title: None,
        blocks: vec![
            CreateDocxBlock {
                text: "一级标题".to_string(),
                is_heading: true,
                heading_level: Some(1),
                font_family: Some("黑体".to_string()),
                font_size: Some(20.0),
                bold: Some(true),
                italic: None,
                underline: None,
                color: Some("#1D4ED8".to_string()),
                align: Some("center".to_string()),
            },
            CreateDocxBlock {
                text: "二级小节".to_string(),
                is_heading: true,
                heading_level: Some(2),
                font_family: None,
                font_size: None,
                bold: None,
                italic: Some(true),
                underline: Some(true),
                color: None,
                align: Some("right".to_string()),
            },
            CreateDocxBlock {
                text: "三级条款".to_string(),
                is_heading: true,
                heading_level: Some(3),
                font_family: None,
                font_size: None,
                bold: None,
                italic: None,
                underline: None,
                color: None,
                align: Some("justify".to_string()),
            },
        ],
        expected_modified_ms: None,
        force_overwrite: false,
    })
    .expect("create rich docx");

    assert_eq!(created.blocks.len(), 3);
    assert_eq!(created.blocks[0].outline_level, Some(1));
    assert_eq!(created.blocks[1].outline_level, Some(2));
    assert_eq!(created.blocks[2].outline_level, Some(3));

    let doc_xml = read_document_xml(&path).expect("read doc xml");
    let doc_str = String::from_utf8(doc_xml).unwrap();
    assert!(doc_str.contains(r#"<w:pStyle w:val="Heading2"/>"#), "{}", doc_str);
    assert!(doc_str.contains(r#"<w:pStyle w:val="Heading3"/>"#), "{}", doc_str);
    assert!(doc_str.contains(r#"<w:jc w:val="center"/>"#), "{}", doc_str);
    assert!(doc_str.contains(r#"<w:jc w:val="right"/>"#), "{}", doc_str);
    assert!(doc_str.contains(r#"<w:jc w:val="both"/>"#), "{}", doc_str);
    assert!(doc_str.contains(r#"<w:color w:val="1D4ED8"/>"#), "{}", doc_str);
    assert!(doc_str.contains(r#"<w:u w:val="single"/>"#), "{}", doc_str);

    let _ = fs::remove_dir_all(&tmp_dir);
}

#[test]
fn docx_patch_inserts_deletes_and_switches_heading_levels_safely() {
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="3"><w:name w:val="heading 3"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>
</w:styles>"#;

    let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
  <w:p><w:r><w:b/><w:t>多格式</w:t></w:r><w:r><w:t>原段</w:t></w:r></w:p>
  <w:p><w:r><w:t>待删旧段</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="1"/><w:spacing w:after="100"/></w:pPr><w:r><w:t>将被改成二级或正文</w:t></w:r></w:p>
</w:body>
</w:document>"#;

    let heading_styles = parse_heading_style_ids(Some(styles_xml));
    assert_eq!(heading_styles.normal.as_deref(), Some("a"));
    assert_eq!(heading_styles.h1, "1");
    assert_eq!(heading_styles.h2, "2");

    let mut updates = HashMap::new();
    // Anchor 0: untouched self + insert_after two new paragraphs (1 heading + 1 body)
    updates.insert(
        0usize,
        PatchTextData {
            text: "多格式原段".to_string(),
            preserve_self: true,
            insert_after: vec![
                PatchTextData {
                    text: "新插入标题".to_string(),
                    heading_level: Some(2),
                    ..Default::default()
                },
                PatchTextData {
                    text: "新插入正文".to_string(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        },
    );
    // Paragraph 1: deleted + trailing insertion
    updates.insert(
        1usize,
        PatchTextData {
            delete: true,
            insert_after: vec![PatchTextData {
                text: "替补段".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        },
    );
    // Paragraph 2: switched from Heading 1 ("1") to Normal ("a") while preserving spacing
    updates.insert(
        2usize,
        PatchTextData {
            text: "已是普通正文".to_string(),
            heading_level: Some(0),
            ..Default::default()
        },
    );

    let outcome =
        patch_document_xml_bytes_with_styles(doc_xml.as_bytes(), &updates, &heading_styles)
            .expect("structural patch");
    assert!(outcome.physically_deleted.contains(&1));
    assert_eq!(outcome.degraded_deletes, 0);

    let out = String::from_utf8(outcome.xml.clone()).unwrap();
    // Multi-run <w:r><w:b/> preserved on untouched anchor 0
    assert!(out.contains("<w:r><w:b/><w:t>多格式</w:t></w:r>"), "{}", out);
    assert!(!out.contains("待删旧段"), "{}", out);
    assert!(out.contains(r#"<w:pStyle w:val="2"/>"#), "{}", out);
    assert!(out.contains(r#"<w:pStyle w:val="a"/>"#), "{}", out);
    assert!(out.contains(r#"<w:spacing w:after="100"/>"#), "{}", out);

    let outline_map = parse_styles_outline_map(styles_xml);
    let reparsed = parse_blocks_from_document_xml_with_styles(&outcome.xml, &outline_map)
        .expect("reparse");
    let texts: Vec<&str> = reparsed.blocks.iter().map(|b| b.text.as_str()).collect();
    assert_eq!(
        texts,
        vec!["多格式原段", "新插入标题", "新插入正文", "替补段", "已是普通正文"]
    );
    assert_eq!(reparsed.blocks[1].outline_level, Some(2));
    assert_eq!(reparsed.blocks[4].outline_level, None);
}

#[test]
fn docx_patch_protects_sectpr_media_and_sole_table_cell_paragraph_on_delete() {
    let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
  <w:p><w:r><w:t>普通可删段</w:t></w:r></w:p>
  <w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>含分节符段</w:t></w:r></w:p>
  <w:p><w:r><w:t>图旁文字</w:t></w:r><w:r><w:drawing><w:inline/></w:drawing></w:r></w:p>
  <w:tbl><w:tr>
    <w:tc><w:p><w:r><w:t>单元格第一段</w:t></w:r></w:p><w:p><w:r><w:t>单元格第二段</w:t></w:r></w:p></w:tc>
  </w:tr></w:tbl>
</w:body>
</w:document>"#;

    let mut updates = HashMap::new();
    for id in 0..=4 {
        updates.insert(
            id,
            PatchTextData {
                delete: true,
                ..Default::default()
            },
        );
    }

    let outcome = patch_document_xml_bytes_with_styles(
        xml.as_bytes(),
        &updates,
        &HeadingStyleIds::default(),
    )
    .expect("safe delete patch");

    // 0 (ordinary) and 3 (first of 2 cell paras) physically deleted;
    // 1 (sectPr), 2 (drawing), and 4 (last remaining cell para) degraded to clearing text!
    assert!(outcome.physically_deleted.contains(&0));
    assert!(outcome.physically_deleted.contains(&3));
    assert!(!outcome.physically_deleted.contains(&1));
    assert!(!outcome.physically_deleted.contains(&2));
    assert!(!outcome.physically_deleted.contains(&4));
    assert_eq!(outcome.degraded_deletes, 3);

    let out = String::from_utf8(outcome.xml.clone()).unwrap();
    assert!(!out.contains("普通可删段"));
    assert!(!out.contains("含分节符段"));
    assert!(!out.contains("图旁文字"));
    assert!(!out.contains("单元格第一段"));
    assert!(!out.contains("单元格第二段"));
    assert!(out.contains("<w:sectPr/>"), "sectPr must survive: {}", out);
    assert!(out.contains("<w:drawing>"), "drawing must survive: {}", out);

    let reparsed = parse_blocks_from_document_xml(&outcome.xml).expect("reparse");
    // 3 surviving blocks (sectPr para, media para, sole remaining table cell para)
    assert_eq!(reparsed.blocks.len(), 3);
    assert_eq!(reparsed.blocks[2].kind, "table_cell");
}

#[test]
fn docx_patch_blocks_inner_roundtrip_with_insert_delete_and_heading() {
    let tmp_dir = unique_test_dir("docx_structural_roundtrip");
    let path = tmp_dir.join("roundtrip.docx");
    let path_str = path.to_string_lossy().into_owned();

    let created = create_docx_inner(CreateDocxRequest {
        target_path: path_str.clone(),
        title: None,
        blocks: vec![
            CreateDocxBlock {
                text: "第一段".to_string(),
                is_heading: false,
                heading_level: None,
                font_family: None,
                font_size: None,
                bold: None,
                italic: None,
                underline: None,
                color: None,
                align: None,
            },
            CreateDocxBlock {
                text: "将被删掉".to_string(),
                is_heading: false,
                heading_level: None,
                font_family: None,
                font_size: None,
                bold: None,
                italic: None,
                underline: None,
                color: None,
                align: None,
            },
            CreateDocxBlock {
                text: "将变标题".to_string(),
                is_heading: false,
                heading_level: None,
                font_family: None,
                font_size: None,
                bold: None,
                italic: None,
                underline: None,
                color: None,
                align: None,
            },
        ],
        expected_modified_ms: None,
        force_overwrite: false,
    })
    .expect("create");
    assert_eq!(created.blocks.len(), 3);

    let updated = patch_docx_blocks_inner(PatchDocxRequest {
        source_docx_path: path_str.clone(),
        target_path: path_str.clone(),
        updates: vec![
            PatchBlockUpdate {
                id: 0,
                text: "第一段".to_string(),
                insert_after: vec![InsertDocxBlock {
                    text: "新增二级标题".to_string(),
                    heading_level: Some(2),
                    ..Default::default()
                }],
                ..Default::default()
            },
            PatchBlockUpdate {
                id: 1,
                text: String::new(),
                delete: true,
                ..Default::default()
            },
            PatchBlockUpdate {
                id: 2,
                text: "已变一级标题".to_string(),
                heading_level: Some(1),
                ..Default::default()
            },
        ],
        expected_modified_ms: None,
        force_overwrite: false,
    })
    .expect("patch roundtrip");

    let texts: Vec<&str> = updated.blocks.iter().map(|b| b.text.as_str()).collect();
    assert_eq!(texts, vec!["第一段", "新增二级标题", "已变一级标题"]);
    let levels: Vec<Option<u8>> = updated.blocks.iter().map(|b| b.outline_level).collect();
    assert_eq!(levels, vec![None, Some(2), Some(1)]);

    let _ = fs::remove_dir_all(&tmp_dir);
}
}
