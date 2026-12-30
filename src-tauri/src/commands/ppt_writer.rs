//! PowerPoint (.pptx) writer and safe local image loader.
//!
//! Produces standard OOXML .pptx archives compatible with PowerPoint, WPS,
//! LibreOffice and LiteOffice's own reader (`ppt.rs`). Every write goes through
//! a sibling temp file, zip package self-validation (`validate_zip_package`),
//! and `atomic_replace` with optimistic-concurrency checks.

use crate::commands::common::{
    atomic_replace, check_existing_file, check_not_externally_modified, file_modified_ms,
    run_blocking, sanitize_xml_text, validate_path_with_ext, validate_zip_package, TempFileGuard,
};
use crate::commands::ppt::{
    image_dimensions, image_mime, image_pixels_fit, DEFAULT_SLIDE_H, DEFAULT_SLIDE_W,
    MAX_FONT_PT, MAX_IMAGE_BYTES, MAX_IMAGE_TOTAL_BYTES,
    MAX_PARAGRAPHS_PER_SHAPE, MAX_PARAGRAPHS_TOTAL, MAX_RUNS_PER_PARAGRAPH, MAX_RUN_CHARS,
    MAX_SHAPES_PER_SLIDE, MAX_SHAPES_TOTAL, MAX_SLIDES, MAX_SLIDE_EMU, MAX_TABLE_CELLS_TOTAL,
    MAX_TABLE_CELL_CHARS, MAX_TABLE_COLS, MAX_TABLE_ROWS_PER_SHAPE, MAX_TEXT_BYTES_TOTAL,
    MIN_FONT_PT, MIN_SLIDE_EMU,
};
use crate::models::{PptImageData, PptParagraph, PptShape, PptSlide, SavePptxRequest, SaveResult};
use base64::engine::general_purpose::STANDARD as BASE64;
use base64::Engine;
use sha2::{Digest, Sha256};
use std::collections::{BTreeSet, HashMap};
use std::fs;
use std::io::Write;
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

const MAX_NOTES_WRITE_CHARS: usize = 20_000;

fn xml_escape(input: &str) -> String {
    let normalized = input.replace("\r\n", "\n").replace('\r', "\n");
    let (clean, _) = sanitize_xml_text(&normalized);
    clean
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn normalize_hex_color(raw: Option<&str>) -> Option<String> {
    let s = raw?.trim().trim_start_matches('#');
    if s.len() == 6 && s.chars().all(|c| c.is_ascii_hexdigit()) {
        Some(s.to_ascii_uppercase())
    } else {
        None
    }
}

fn sanitize_font_attr(raw: Option<&str>) -> Option<String> {
    let s = raw?.trim();
    if s.is_empty() || s.chars().count() > 64 {
        return None;
    }
    if s.chars().any(|c| {
        c.is_control()
            || matches!(
                c,
                '"' | '\'' | ';' | '{' | '}' | '<' | '>' | '(' | ')' | '\\' | '&'
            )
    }) {
        return None;
    }
    Some(xml_escape(s))
}

struct MediaEntry {
    file_name: String,
    ext: String,
    mime: &'static str,
    bytes: Vec<u8>,
}

fn parse_data_uri(uri: &str) -> Result<(&'static str, &'static str, Vec<u8>), String> {
    let rest = uri
        .strip_prefix("data:")
        .ok_or_else(|| "图片数据格式无效（缺少 data: 前缀）".to_string())?;
    let (meta, b64) = rest
        .split_once(";base64,")
        .ok_or_else(|| "图片数据必须为 Base64 编码".to_string())?;
    let (mime, ext): (&'static str, &'static str) = match meta.to_ascii_lowercase().as_str() {
        "image/png" => ("image/png", "png"),
        "image/jpeg" | "image/jpg" => ("image/jpeg", "jpeg"),
        "image/gif" => ("image/gif", "gif"),
        "image/bmp" => ("image/bmp", "bmp"),
        "image/webp" => ("image/webp", "webp"),
        other => return Err(format!("不支持的图片类型: {}", other)),
    };
    if b64.len() as u64 > MAX_IMAGE_BYTES * 2 {
        return Err("单张图片过大，超过上限".to_string());
    }
    let bytes = BASE64
        .decode(b64.trim())
        .map_err(|_| "图片 Base64 数据损坏".to_string())?;
    if bytes.len() as u64 > MAX_IMAGE_BYTES {
        return Err(format!(
            "单张图片超过 {:.0} MB 上限",
            MAX_IMAGE_BYTES as f64 / 1_048_576.0
        ));
    }
    Ok((mime, ext, bytes))
}

fn clamp_slide_size(w: i64, h: i64) -> (i64, i64) {
    let sw = if w > 0 {
        w.clamp(MIN_SLIDE_EMU, MAX_SLIDE_EMU)
    } else {
        DEFAULT_SLIDE_W
    };
    let sh = if h > 0 {
        h.clamp(MIN_SLIDE_EMU, MAX_SLIDE_EMU)
    } else {
        DEFAULT_SLIDE_H
    };
    (sw, sh)
}

fn frac_to_emu(frac: f64, total: i64, min_val: i64, max_val: i64) -> i64 {
    if !frac.is_finite() {
        return min_val.max(0);
    }
    ((frac * total as f64).round() as i64).clamp(min_val, max_val)
}

fn write_run_xml(out: &mut String, run: &crate::models::PptRun) {
    let sz = run
        .font_size
        .filter(|v| v.is_finite() && *v > 0.0)
        .map(|v| (v.clamp(MIN_FONT_PT, MAX_FONT_PT) * 100.0).round() as i64)
        .unwrap_or(1800);
    let mut rpr_attrs = format!(r#" lang="zh-CN" sz="{}""#, sz);
    if run.bold {
        rpr_attrs.push_str(r#" b="1""#);
    }
    if run.italic {
        rpr_attrs.push_str(r#" i="1""#);
    }
    if run.underline {
        rpr_attrs.push_str(r#" u="sng""#);
    }
    rpr_attrs.push_str(r#" dirty="0""#);

    let mut rpr_inner = String::new();
    if let Some(hex) = normalize_hex_color(run.color.as_deref()) {
        rpr_inner.push_str(&format!(
            r#"<a:solidFill><a:srgbClr val="{}"/></a:solidFill>"#,
            hex
        ));
    }
    if let Some(latin) = sanitize_font_attr(run.latin_font.as_deref()) {
        rpr_inner.push_str(&format!(r#"<a:latin typeface="{}"/>"#, latin));
    }
    if let Some(ea) = sanitize_font_attr(run.east_asian_font.as_deref()) {
        rpr_inner.push_str(&format!(r#"<a:ea typeface="{}"/>"#, ea));
    }

    let rpr_xml = if rpr_inner.is_empty() {
        format!(r#"<a:rPr{}/>"#, rpr_attrs)
    } else {
        format!(r#"<a:rPr{}>{}</a:rPr>"#, rpr_attrs, rpr_inner)
    };

    let normalized = run.text.replace("\r\n", "\n").replace('\r', "\n");
    let parts: Vec<&str> = normalized.split('\n').collect();
    for (idx, seg) in parts.iter().enumerate() {
        if idx > 0 {
            out.push_str(&format!(r#"<a:br>{}</a:br>"#, rpr_xml));
        }
        out.push_str(&format!(
            r#"<a:r>{}<a:t xml:space="preserve">{}</a:t></a:r>"#,
            rpr_xml,
            xml_escape(seg)
        ));
    }
}

fn write_paragraph_xml(out: &mut String, para: &PptParagraph) {
    let mut ppr_attrs = String::new();
    if let Some(align) = para.align.as_deref() {
        let algn = match align {
            "center" => "ctr",
            "right" => "r",
            "justify" => "just",
            _ => "l",
        };
        ppr_attrs.push_str(&format!(r#" algn="{}""#, algn));
    }
    let lvl = para.level.min(8);
    if lvl > 0 {
        ppr_attrs.push_str(&format!(r#" lvl="{}""#, lvl));
    }

    let mut ppr_children = String::new();
    if let Some(ls) = para.line_spacing {
        if ls.is_finite() {
            let pct = (ls.clamp(0.5, 3.0) * 100_000.0).round() as i64;
            ppr_children.push_str(&format!(r#"<a:lnSpc><a:spcPct val="{}"/></a:lnSpc>"#, pct));
        }
    }
    if let Some(sb) = para.space_before_pt {
        if sb.is_finite() && sb > 0.0 {
            let pts = (sb.clamp(0.0, 200.0) * 100.0).round() as i64;
            ppr_children.push_str(&format!(r#"<a:spcBef><a:spcPts val="{}"/></a:spcBef>"#, pts));
        }
    }
    if let Some(sa) = para.space_after_pt {
        if sa.is_finite() && sa > 0.0 {
            let pts = (sa.clamp(0.0, 200.0) * 100.0).round() as i64;
            ppr_children.push_str(&format!(r#"<a:spcAft><a:spcPts val="{}"/></a:spcAft>"#, pts));
        }
    }

    out.push_str("<a:p>");
    if !ppr_attrs.is_empty() || !ppr_children.is_empty() {
        if ppr_children.is_empty() {
            out.push_str(&format!(r#"<a:pPr{}/>"#, ppr_attrs));
        } else {
            out.push_str(&format!(r#"<a:pPr{}>{}</a:pPr>"#, ppr_attrs, ppr_children));
        }
    }
    if para.runs.is_empty() {
        out.push_str(r#"<a:endParaRPr lang="zh-CN" sz="1800" dirty="0"/>"#);
    } else {
        for run in &para.runs {
            write_run_xml(out, run);
        }
    }
    out.push_str("</a:p>");
}

fn write_text_shape_xml(
    out: &mut String,
    shape_id: usize,
    shape: &PptShape,
    slide_w: i64,
    slide_h: i64,
) {
    let x = frac_to_emu(shape.x, slide_w, -slide_w, slide_w * 2);
    let y = frac_to_emu(shape.y, slide_h, -slide_h, slide_h * 2);
    let w = frac_to_emu(shape.w, slide_w, 91_440, slide_w * 3);
    let h = frac_to_emu(shape.h, slide_h, 91_440, slide_h * 3);

    let prst = match shape.shape_preset.as_deref() {
        Some("roundRect") => "roundRect",
        Some("ellipse") => "ellipse",
        _ => "rect",
    };

    let fill_xml = match normalize_hex_color(shape.fill_color.as_deref()) {
        Some(hex) => format!(r#"<a:solidFill><a:srgbClr val="{}"/></a:solidFill>"#, hex),
        None => "<a:noFill/>".to_string(),
    };

    let ln_xml = match normalize_hex_color(shape.border_color.as_deref()) {
        Some(hex) => {
            let pt = shape
                .border_width_pt
                .filter(|v| v.is_finite() && *v > 0.0)
                .unwrap_or(1.0)
                .clamp(0.25, 24.0);
            let w_emu = (pt * 12_700.0).round() as i64;
            format!(
                r#"<a:ln w="{}"><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:ln>"#,
                w_emu, hex
            )
        }
        None => "<a:ln><a:noFill/></a:ln>".to_string(),
    };

    let wrap_attr = if shape.wrap_none {
        r#" wrap="none""#
    } else {
        r#" wrap="square""#
    };
    let anchor_attr = match shape.anchor.as_deref() {
        Some("middle") => r#" anchor="ctr""#,
        Some("bottom") => r#" anchor="b""#,
        Some("top") => r#" anchor="t""#,
        _ => "",
    };
    let l_ins = frac_to_emu(shape.inset_l, slide_w, 0, slide_w / 4);
    let t_ins = frac_to_emu(shape.inset_t, slide_h, 0, slide_h / 4);
    let r_ins = frac_to_emu(shape.inset_r, slide_w, 0, slide_w / 4);
    let b_ins = frac_to_emu(shape.inset_b, slide_h, 0, slide_h / 4);

    out.push_str(&format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{}" name="Shape {}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm><a:prstGeom prst="{}"><a:avLst/></a:prstGeom>{}{}</p:spPr><p:txBody><a:bodyPr{} lIns="{}" tIns="{}" rIns="{}" bIns="{}"{}/><a:lstStyle/>"#,
        shape_id, shape_id, x, y, w, h, prst, fill_xml, ln_xml, wrap_attr, l_ins, t_ins, r_ins, b_ins, anchor_attr
    ));

    if shape.paragraphs.is_empty() {
        out.push_str(r#"<a:p><a:endParaRPr lang="zh-CN" sz="1800" dirty="0"/></a:p>"#);
    } else {
        for para in &shape.paragraphs {
            write_paragraph_xml(out, para);
        }
    }
    out.push_str("</p:txBody></p:sp>");
}

fn write_image_shape_xml(
    out: &mut String,
    shape_id: usize,
    shape: &PptShape,
    rid: &str,
    slide_w: i64,
    slide_h: i64,
) {
    let x = frac_to_emu(shape.x, slide_w, -slide_w, slide_w * 2);
    let y = frac_to_emu(shape.y, slide_h, -slide_h, slide_h * 2);
    let w = frac_to_emu(shape.w, slide_w, 91_440, slide_w * 3);
    let h = frac_to_emu(shape.h, slide_h, 91_440, slide_h * 3);

    out.push_str(&format!(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="{}" name="Picture {}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
        shape_id, shape_id, rid, x, y, w, h
    ));
}

fn write_table_shape_xml(
    out: &mut String,
    shape_id: usize,
    shape: &PptShape,
    slide_w: i64,
    slide_h: i64,
) {
    let x = frac_to_emu(shape.x, slide_w, -slide_w, slide_w * 2);
    let y = frac_to_emu(shape.y, slide_h, -slide_h, slide_h * 2);
    let w = frac_to_emu(shape.w, slide_w, 182_880, slide_w * 3);
    let h = frac_to_emu(shape.h, slide_h, 182_880, slide_h * 3);

    let row_count = shape.table_rows.len().max(1);
    let col_count = shape
        .table_rows
        .iter()
        .map(|r| r.len())
        .max()
        .unwrap_or(1)
        .max(1);
    let col_w = (w / col_count as i64).max(91_440);
    let row_h = (h / row_count as i64).max(91_440);

    out.push_str(&format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{}" name="Table {}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>"#,
        shape_id, shape_id, x, y, w, h
    ));
    for _ in 0..col_count {
        out.push_str(&format!(r#"<a:gridCol w="{}"/>"#, col_w));
    }
    out.push_str("</a:tblGrid>");

    for (r_idx, row) in shape.table_rows.iter().enumerate() {
        out.push_str(&format!(r#"<a:tr h="{}">"#, row_h));
        let is_header = r_idx == 0;
        for c_idx in 0..col_count {
            let cell_text = row.get(c_idx).map(String::as_str).unwrap_or("");
            let bg_xml = if is_header {
                r#"<a:solidFill><a:srgbClr val="F1F5F9"/></a:solidFill>"#
            } else {
                r#"<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>"#
            };
            let bold_attr = if is_header { r#" b="1""# } else { "" };
            let borders_xml = r#"<a:lnL w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnL><a:lnR w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnR><a:lnT w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnT><a:lnB w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnB>"#;

            let mut text_runs = String::new();
            let normalized = cell_text.replace("\r\n", "\n").replace('\r', "\n");
            for (line_idx, seg) in normalized.split('\n').enumerate() {
                if line_idx > 0 {
                    text_runs.push_str(&format!(
                        r#"<a:br><a:rPr lang="zh-CN" sz="1300"{} dirty="0"/></a:br>"#,
                        bold_attr
                    ));
                }
                text_runs.push_str(&format!(
                    r#"<a:r><a:rPr lang="zh-CN" sz="1300"{} dirty="0"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t xml:space="preserve">{}</a:t></a:r>"#,
                    bold_attr,
                    xml_escape(seg)
                ));
            }
            out.push_str(&format!(
                r#"<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>{}</a:p></a:txBody><a:tcPr anchor="ctr">{}{}</a:tcPr></a:tc>"#,
                text_runs, borders_xml, bg_xml
            ));
        }
        out.push_str("</a:tr>");
    }
    out.push_str("</a:tbl></a:graphicData></a:graphic></p:graphicFrame>");
}

const PRESENTATION_MASTER_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4000"/></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="2000"/></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:defPPr><a:defRPr lang="zh-CN"/></a:defPPr></p:otherStyle>
  </p:txStyles>
</p:sldMaster>"#;

const SLIDE_LAYOUT_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"#;

const THEME_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="LiteOffice Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E293B"/></a:dk2>
      <a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="C2410C"/></a:accent1>
      <a:accent2><a:srgbClr val="1D4ED8"/></a:accent2>
      <a:accent3><a:srgbClr val="15803D"/></a:accent3>
      <a:accent4><a:srgbClr val="B45309"/></a:accent4>
      <a:accent5><a:srgbClr val="0F766E"/></a:accent5>
      <a:accent6><a:srgbClr val="475569"/></a:accent6>
      <a:hlink><a:srgbClr val="1D4ED8"/></a:hlink>
      <a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="LiteOffice Fonts">
      <a:majorFont>
        <a:latin typeface="Calibri"/>
        <a:ea typeface="Microsoft YaHei"/>
        <a:cs typeface=""/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Calibri"/>
        <a:ea typeface="Microsoft YaHei"/>
        <a:cs typeface=""/>
      </a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="28575" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"#;

fn validate_limits_and_collect_media(
    slides: &[PptSlide],
) -> Result<(Vec<MediaEntry>, HashMap<String, usize>), String> {
    if slides.is_empty() {
        return Err("至少需要保留 1 页幻灯片才能保存".to_string());
    }
    if slides.len() > MAX_SLIDES {
        return Err(format!("幻灯片数量超过上限（最多 {} 页）", MAX_SLIDES));
    }

    let mut shapes_total = 0usize;
    let mut paragraphs_total = 0usize;
    let mut text_bytes_total = 0usize;
    let mut table_cells_total = 0usize;

    let mut media_entries: Vec<MediaEntry> = Vec::new();
    let mut hash_to_media_idx: HashMap<[u8; 32], usize> = HashMap::new();
    let mut uri_to_media_idx: HashMap<String, usize> = HashMap::new();
    let mut total_media_bytes: u64 = 0;
    let mut total_pixels: u64 = 0;

    for (s_idx, slide) in slides.iter().enumerate() {
        if slide.shapes.len() > MAX_SHAPES_PER_SLIDE {
            return Err(format!("第 {} 页元素数量超过上限", s_idx + 1));
        }
        shapes_total += slide.shapes.len();
        if shapes_total > MAX_SHAPES_TOTAL {
            return Err("演示文稿总元素数量超过上限".to_string());
        }
        if let Some(notes) = slide.notes.as_deref() {
            if notes.chars().count() > MAX_NOTES_WRITE_CHARS {
                return Err(format!("第 {} 页演讲者备注过长", s_idx + 1));
            }
        }
        for shape in &slide.shapes {
            if shape.paragraphs.len() > MAX_PARAGRAPHS_PER_SHAPE {
                return Err("单个文本框段落数超过上限".to_string());
            }
            paragraphs_total += shape.paragraphs.len();
            if paragraphs_total > MAX_PARAGRAPHS_TOTAL {
                return Err("演示文稿总段落数超过上限".to_string());
            }
            for para in &shape.paragraphs {
                if para.runs.len() > MAX_RUNS_PER_PARAGRAPH {
                    return Err("单个段落样式分段过多".to_string());
                }
                for run in &para.runs {
                    if run.text.chars().count() > MAX_RUN_CHARS {
                        return Err("单个文本片段长度超过上限".to_string());
                    }
                    text_bytes_total += run.text.len();
                    if text_bytes_total > MAX_TEXT_BYTES_TOTAL {
                        return Err("演示文稿文字总字节数超过上限".to_string());
                    }
                }
            }
            if shape.kind == "table" {
                if shape.table_rows.len() > MAX_TABLE_ROWS_PER_SHAPE {
                    return Err("表格行数超过上限".to_string());
                }
                for row in &shape.table_rows {
                    if row.len() > MAX_TABLE_COLS {
                        return Err("表格列数超过上限".to_string());
                    }
                    table_cells_total += row.len();
                    if table_cells_total > MAX_TABLE_CELLS_TOTAL {
                        return Err("演示文稿表格单元格总数超过上限".to_string());
                    }
                    for cell in row {
                        if cell.chars().count() > MAX_TABLE_CELL_CHARS {
                            return Err("表格单元格内容过长".to_string());
                        }
                    }
                }
            }
            if shape.kind == "image" {
                if let Some(uri) = shape.image_data_uri.as_deref() {
                    if !uri_to_media_idx.contains_key(uri) {
                        let (mime, ext, bytes) = parse_data_uri(uri)?;
                        let (w, h) = image_dimensions(&bytes, mime)
                            .ok_or_else(|| "图片格式校验失败或尺寸异常".to_string())?;
                        let mut hasher = Sha256::new();
                        hasher.update(&bytes);
                        let digest: [u8; 32] = hasher.finalize().into();

                        let idx = if let Some(&existing_idx) = hash_to_media_idx.get(&digest) {
                            existing_idx
                        } else {
                            let new_bytes = bytes.len() as u64;
                            if total_media_bytes.saturating_add(new_bytes) > MAX_IMAGE_TOTAL_BYTES {
                                return Err("演示文稿内嵌图片总大小超过 32 MB 上限".to_string());
                            }
                            if !image_pixels_fit(w, h, total_pixels) {
                                return Err("演示文稿内嵌图片像素尺寸超过上限".to_string());
                            }
                            total_media_bytes += new_bytes;
                            total_pixels += w as u64 * h as u64;
                            let idx = media_entries.len();
                            media_entries.push(MediaEntry {
                                file_name: format!("image{}.{}", idx + 1, ext),
                                ext: ext.to_string(),
                                mime,
                                bytes,
                            });
                            hash_to_media_idx.insert(digest, idx);
                            idx
                        };
                        uri_to_media_idx.insert(uri.to_string(), idx);
                    }
                }
            }
        }
    }

    Ok((media_entries, uri_to_media_idx))
}

fn build_pptx_file(
    target_path: &Path,
    slide_w: i64,
    slide_h: i64,
    slides: &[PptSlide],
) -> Result<Vec<String>, String> {
    let (media_entries, uri_to_media_idx) = validate_limits_and_collect_media(slides)?;

    let (mut tmp_guard, tmp_file) = TempFileGuard::create_next_to(target_path, "pptx")?;
    let mut zip = ZipWriter::new(tmp_file);
    let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let stored_opts = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);

    let mut image_ext_mimes: BTreeSet<(&str, &str)> = BTreeSet::new();
    for m in &media_entries {
        image_ext_mimes.insert((m.ext.as_str(), m.mime));
    }

    // 1. [Content_Types].xml
    let mut content_types = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>"#,
    );
    for (ext, mime) in image_ext_mimes {
        content_types.push_str(&format!(
            "\n  <Default Extension=\"{}\" ContentType=\"{}\"/>",
            ext, mime
        ));
    }
    content_types.push_str(
        r#"
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>"#,
    );
    for (idx, slide) in slides.iter().enumerate() {
        let n = idx + 1;
        content_types.push_str(&format!(
            "\n  <Override PartName=\"/ppt/slides/slide{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>",
            n
        ));
        if slide
            .notes
            .as_deref()
            .map(|t| !t.trim().is_empty())
            .unwrap_or(false)
        {
            content_types.push_str(&format!(
                "\n  <Override PartName=\"/ppt/notesSlides/notesSlide{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml\"/>",
                n
            ));
        }
    }
    content_types.push_str("\n</Types>");

    // 2. Package rels & docProps
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"#;

    let core_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:creator>LiteOffice</dc:creator>
</cp:coreProperties>"#;

    let app_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>LiteOffice</Application>
  <Slides>{}</Slides>
</Properties>"#,
        slides.len()
    );

    // 3. presentation.xml & rels
    let mut pres_rels = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>"#,
    );
    let mut sld_id_lst = String::new();
    for idx in 0..slides.len() {
        let n = idx + 1;
        let rid = idx + 3;
        let sld_id = 256 + idx;
        pres_rels.push_str(&format!(
            "\n  <Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slides/slide{}.xml\"/>",
            rid, n
        ));
        sld_id_lst.push_str(&format!(
            "<p:sldId id=\"{}\" r:id=\"rId{}\"/>",
            sld_id, rid
        ));
    }
    pres_rels.push_str("\n</Relationships>");

    let sld_sz_type = if slide_w * 3 == slide_h * 4 {
        "screen4x3"
    } else if slide_w * 9 == slide_h * 16 {
        "screen16x9"
    } else {
        "custom"
    };
    let presentation_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>{}</p:sldIdLst>
  <p:sldSz cx="{}" cy="{}" type="{}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"#,
        sld_id_lst, slide_w, slide_h, sld_sz_type
    );

    let master_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"#;

    let layout_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"#;

    for (name, content) in [
        ("[Content_Types].xml", content_types.as_str()),
        ("_rels/.rels", root_rels),
        ("docProps/core.xml", core_xml),
        ("docProps/app.xml", app_xml.as_str()),
        ("ppt/presentation.xml", presentation_xml.as_str()),
        ("ppt/_rels/presentation.xml.rels", pres_rels.as_str()),
        ("ppt/slideMasters/slideMaster1.xml", PRESENTATION_MASTER_XML),
        ("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels),
        ("ppt/slideLayouts/slideLayout1.xml", SLIDE_LAYOUT_XML),
        ("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels),
        ("ppt/theme/theme1.xml", THEME_XML),
    ] {
        zip.start_file(name, opts).map_err(|e| e.to_string())?;
        zip.write_all(content.as_bytes()).map_err(|e| e.to_string())?;
    }

    // 4. Write deduplicated media
    for m in &media_entries {
        let entry_name = format!("ppt/media/{}", m.file_name);
        zip.start_file(&entry_name, stored_opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(&m.bytes).map_err(|e| e.to_string())?;
    }

    // 5. Write slides & notesSlides
    for (idx, slide) in slides.iter().enumerate() {
        let n = idx + 1;
        let mut slide_rels = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>"#,
        );
        let mut next_rid = 2usize;

        let mut slide_xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld>"#,
        );
        if let Some(bg_hex) = normalize_hex_color(slide.background_color.as_deref()) {
            slide_xml.push_str(&format!(
                r#"<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>"#,
                bg_hex
            ));
        }
        slide_xml.push_str(
            r#"<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>"#,
        );

        let mut shape_id = 2usize;
        for shape in &slide.shapes {
            if shape.kind == "table" && !shape.table_rows.is_empty() {
                write_table_shape_xml(&mut slide_xml, shape_id, shape, slide_w, slide_h);
                shape_id += 1;
            } else if shape.kind == "image" {
                if let Some(uri) = shape.image_data_uri.as_deref() {
                    if let Some(&m_idx) = uri_to_media_idx.get(uri) {
                        let rid = format!("rId{}", next_rid);
                        next_rid += 1;
                        slide_rels.push_str(&format!(
                            "\n  <Relationship Id=\"{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/{}\"/>",
                            rid, media_entries[m_idx].file_name
                        ));
                        write_image_shape_xml(&mut slide_xml, shape_id, shape, &rid, slide_w, slide_h);
                        shape_id += 1;
                    }
                }
            } else {
                write_text_shape_xml(&mut slide_xml, shape_id, shape, slide_w, slide_h);
                shape_id += 1;
            }
        }
        slide_xml.push_str("</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>");

        if let Some(notes_text) = slide.notes.as_deref().filter(|t| !t.trim().is_empty()) {
            let notes_rid = format!("rId{}", next_rid);
            slide_rels.push_str(&format!(
                "\n  <Relationship Id=\"{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide\" Target=\"../notesSlides/notesSlide{}.xml\"/>",
                notes_rid, n
            ));

            let mut notes_paras = String::new();
            let normalized = notes_text.replace("\r\n", "\n").replace('\r', "\n");
            for line in normalized.split('\n') {
                notes_paras.push_str(&format!(
                    r#"<a:p><a:r><a:rPr lang="zh-CN" dirty="0"/><a:t xml:space="preserve">{}</a:t></a:r></a:p>"#,
                    xml_escape(line)
                ));
            }
            let notes_xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>"#,
                notes_paras
            );
            let notes_rels = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{}.xml"/>
</Relationships>"#,
                n
            );

            zip.start_file(format!("ppt/notesSlides/notesSlide{}.xml", n), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(notes_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file(format!("ppt/notesSlides/_rels/notesSlide{}.xml.rels", n), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(notes_rels.as_bytes())
                .map_err(|e| e.to_string())?;
        }

        slide_rels.push_str("\n</Relationships>");

        zip.start_file(format!("ppt/slides/slide{}.xml", n), opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(slide_xml.as_bytes())
            .map_err(|e| e.to_string())?;
        zip.start_file(format!("ppt/slides/_rels/slide{}.xml.rels", n), opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(slide_rels.as_bytes())
            .map_err(|e| e.to_string())?;
    }

    let finished = zip.finish().map_err(|e| e.to_string())?;
    finished
        .sync_all()
        .map_err(|e| format!("同步临时演示文稿失败: {}", e))?;
    drop(finished);

    validate_zip_package(&tmp_guard.path)
        .map_err(|e| format!("生成演示文稿校验失败，已中止保存: {}", e))?;
    let warnings = atomic_replace(&tmp_guard.path, target_path)?
        .map(|w| vec![w])
        .unwrap_or_default();
    tmp_guard.disarm();
    Ok(warnings)
}

fn save_pptx_inner(req: SavePptxRequest) -> Result<SaveResult, String> {
    let target = validate_path_with_ext(&req.target_path, &["pptx"])?;
    check_not_externally_modified(&target, req.expected_modified_ms, req.force_overwrite)?;
    let (slide_w, slide_h) = clamp_slide_size(req.slide_width_emu, req.slide_height_emu);
    let warnings = build_pptx_file(&target, slide_w, slide_h, &req.slides)?;
    Ok(SaveResult {
        path: target.to_string_lossy().into_owned(),
        file_modified_ms: file_modified_ms(&target),
        warnings,
    })
}

#[tauri::command]
pub async fn save_pptx(req: SavePptxRequest) -> Result<SaveResult, String> {
    run_blocking(move || save_pptx_inner(req)).await
}

fn read_ppt_image_inner(path: String) -> Result<PptImageData, String> {
    let path = validate_path_with_ext(&path, &["png", "jpg", "jpeg", "gif", "bmp", "webp"])?;
    check_existing_file(&path, MAX_IMAGE_BYTES)?;
    let mime = image_mime(&path.to_string_lossy())
        .ok_or_else(|| "不支持的图片文件格式".to_string())?;
    let bytes = fs::read(&path).map_err(|e| format!("读取图片失败: {}", e))?;
    if bytes.len() as u64 > MAX_IMAGE_BYTES {
        return Err(format!(
            "图片过大，超过 {:.0} MB 上限",
            MAX_IMAGE_BYTES as f64 / 1_048_576.0
        ));
    }
    let (width, height) = image_dimensions(&bytes, mime)
        .ok_or_else(|| "图片文件损坏或扩展名与实际格式不匹配".to_string())?;
    if !image_pixels_fit(width, height, 0) {
        return Err(format!(
            "图片分辨率过高（{}×{}），已超过安全上限",
            width, height
        ));
    }
    Ok(PptImageData {
        data_uri: format!("data:{};base64,{}", mime, BASE64.encode(&bytes)),
        width,
        height,
        mime: mime.to_string(),
    })
}

#[tauri::command]
pub async fn read_ppt_image(path: String) -> Result<PptImageData, String> {
    run_blocking(move || read_ppt_image_inner(path)).await
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::commands::common::unique_test_dir;
    use crate::commands::ppt::load_pptx;
    use crate::models::PptRun;
    use std::fs::File;
    use zip::ZipArchive;

    const PNG_1X1: [u8; 67] = [
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];

    #[test]
    fn pptx_save_and_reload_roundtrip() {
        let dir = unique_test_dir("ppt-roundtrip");
        let target = dir.join("deck.pptx");
        let png_uri = format!("data:image/png;base64,{}", BASE64.encode(PNG_1X1));

        let req = SavePptxRequest {
            target_path: target.to_string_lossy().into_owned(),
            slide_width_emu: DEFAULT_SLIDE_W,
            slide_height_emu: DEFAULT_SLIDE_H,
            slides: vec![
                PptSlide {
                    background_color: Some("#0F172A".to_string()),
                    notes: Some("第一页备注\n第二行备注".to_string()),
                    shapes: vec![
                        PptShape {
                            kind: "text".to_string(),
                            x: 0.08,
                            y: 0.12,
                            w: 0.84,
                            h: 0.25,
                            shape_preset: Some("roundRect".to_string()),
                            fill_color: Some("#1E293B".to_string()),
                            border_color: Some("#38BDF8".to_string()),
                            border_width_pt: Some(2.0),
                            anchor: Some("middle".to_string()),
                            inset_l: 0.02,
                            inset_t: 0.01,
                            inset_r: 0.02,
                            inset_b: 0.01,
                            paragraphs: vec![PptParagraph {
                                align: Some("center".to_string()),
                                level: 0,
                                line_spacing: Some(1.5),
                                space_before_pt: Some(4.0),
                                space_after_pt: Some(6.0),
                                runs: vec![PptRun {
                                    text: "标题第一行\n第二行".to_string(),
                                    bold: true,
                                    italic: true,
                                    underline: true,
                                    font_size: Some(36.0),
                                    color: Some("#F8FAFC".to_string()),
                                    latin_font: Some("Arial".to_string()),
                                    east_asian_font: Some("Microsoft YaHei".to_string()),
                                }],
                            }],
                            ..Default::default()
                        },
                        PptShape {
                            kind: "image".to_string(),
                            x: 0.1,
                            y: 0.5,
                            w: 0.2,
                            h: 0.2,
                            image_data_uri: Some(png_uri.clone()),
                            ..Default::default()
                        },
                    ],
                },
                PptSlide {
                    background_color: None,
                    notes: None,
                    shapes: vec![
                        PptShape {
                            kind: "image".to_string(),
                            x: 0.6,
                            y: 0.1,
                            w: 0.2,
                            h: 0.2,
                            image_data_uri: Some(png_uri.clone()),
                            ..Default::default()
                        },
                        PptShape {
                            kind: "table".to_string(),
                            x: 0.08,
                            y: 0.35,
                            w: 0.84,
                            h: 0.5,
                            table_rows: vec![
                                vec!["项目".to_string(), "数值".to_string()],
                                vec!["A".to_string(), "100".to_string()],
                                vec!["B".to_string(), "200".to_string()],
                            ],
                            ..Default::default()
                        },
                    ],
                },
            ],
            expected_modified_ms: None,
            force_overwrite: false,
        };

        let saved = save_pptx_inner(req).expect("save_pptx_inner");
        assert!(saved.file_modified_ms.is_some());

        // Verify media deduplication in zip archive (1 image entry instead of 2).
        let file = File::open(&target).unwrap();
        let archive = ZipArchive::new(file).unwrap();
        let media_count = archive
            .file_names()
            .filter(|n| n.starts_with("ppt/media/"))
            .count();
        assert_eq!(media_count, 1);

        // Reload via load_pptx and verify roundtrip fidelity.
        let loaded = load_pptx(&target, &target, "pptx", "pptx_native", None, vec![]).unwrap();
        assert!(loaded.is_liteoffice_native);
        assert!(!loaded.has_unsupported_features);
        assert!(loaded.notice.is_none());
        assert_eq!(loaded.slides.len(), 2);

        let s0 = &loaded.slides[0];
        assert_eq!(s0.background_color.as_deref(), Some("#0F172A"));
        assert_eq!(s0.notes.as_deref(), Some("第一页备注\n第二行备注"));
        assert_eq!(s0.shapes.len(), 2);
        let title = &s0.shapes[0];
        assert_eq!(title.shape_preset.as_deref(), Some("roundRect"));
        assert_eq!(title.fill_color.as_deref(), Some("#1E293B"));
        assert_eq!(title.border_color.as_deref(), Some("#38BDF8"));
        assert!((title.border_width_pt.unwrap() - 2.0).abs() < 1e-4);
        let run = &title.paragraphs[0].runs[0];
        assert!(run.bold && run.italic && run.underline);
        let full_text: String = title.paragraphs[0]
            .runs
            .iter()
            .map(|r| r.text.as_str())
            .collect();
        assert_eq!(full_text, "标题第一行\n第二行");
        assert_eq!(run.color.as_deref(), Some("#F8FAFC"));

        let s1 = &loaded.slides[1];
        assert_eq!(s1.shapes[0].image_data_uri.as_deref(), Some(png_uri.as_str()));
        assert_eq!(s1.shapes[1].kind, "table");
        assert_eq!(s1.shapes[1].table_rows.len(), 3);
        assert_eq!(s1.shapes[1].table_rows[1], vec!["A", "100"]);

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn save_pptx_rejects_external_modification_unless_forced() {
        let dir = unique_test_dir("ppt-optimistic");
        let target = dir.join("lock.pptx");
        let base_slide = vec![PptSlide::default()];
        let first = save_pptx_inner(SavePptxRequest {
            target_path: target.to_string_lossy().into_owned(),
            slide_width_emu: DEFAULT_SLIDE_W,
            slide_height_emu: DEFAULT_SLIDE_H,
            slides: base_slide.clone(),
            expected_modified_ms: None,
            force_overwrite: false,
        })
        .unwrap();
        let stale_ms = first.file_modified_ms.unwrap().saturating_sub(10_000);
        let err = save_pptx_inner(SavePptxRequest {
            target_path: target.to_string_lossy().into_owned(),
            slide_width_emu: DEFAULT_SLIDE_W,
            slide_height_emu: DEFAULT_SLIDE_H,
            slides: base_slide.clone(),
            expected_modified_ms: Some(stale_ms),
            force_overwrite: false,
        })
        .unwrap_err();
        assert!(err.starts_with("EXTERNAL_MODIFIED"));

        assert!(save_pptx_inner(SavePptxRequest {
            target_path: target.to_string_lossy().into_owned(),
            slide_width_emu: DEFAULT_SLIDE_W,
            slide_height_emu: DEFAULT_SLIDE_H,
            slides: base_slide,
            expected_modified_ms: Some(stale_ms),
            force_overwrite: true,
        })
        .is_ok());
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn read_ppt_image_validates_magic_and_dimensions() {
        let dir = unique_test_dir("ppt-image");
        let valid = dir.join("ok.png");
        fs::write(&valid, PNG_1X1).unwrap();
        let loaded = read_ppt_image_inner(valid.to_string_lossy().into_owned()).unwrap();
        assert_eq!((loaded.width, loaded.height), (1, 1));
        assert_eq!(loaded.mime, "image/png");
        assert!(loaded.data_uri.starts_with("data:image/png;base64,"));

        let spoofed = dir.join("fake.png");
        fs::write(&spoofed, b"<svg>not a png</svg>").unwrap();
        assert!(read_ppt_image_inner(spoofed.to_string_lossy().into_owned()).is_err());

        let _ = fs::remove_dir_all(&dir);
    }
}
