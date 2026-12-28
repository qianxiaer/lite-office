use crate::commands::common::{
    atomic_replace, check_existing_file, check_not_externally_modified, file_modified_ms,
    run_blocking, validate_path_with_ext, TempFileGuard,
};
use crate::models::{MarkdownDocumentData, SaveMarkdownRequest, SaveResult};
use encoding_rs::GB18030;
use std::fs;
use std::io::Write;
use std::path::Path;

const MAX_MARKDOWN_BYTES: u64 = 16 * 1024 * 1024;

fn extract_file_name(path: &Path) -> String {
    path.file_name()
        .and_then(|n| n.to_str())
        .unwrap_or("未命名笔记.md")
        .to_string()
}

fn decode_markdown_bytes(bytes: &[u8]) -> (String, String, Vec<String>) {
    let mut warnings = Vec::new();
    if bytes.starts_with(&[0xEF, 0xBB, 0xBF]) {
        let rest = &bytes[3..];
        let text = match std::str::from_utf8(rest) {
            Ok(s) => s.to_string(),
            Err(_) => {
                warnings.push("文件包含无效 UTF-8 字节，已使用替换字符显示。".to_string());
                String::from_utf8_lossy(rest).into_owned()
            }
        };
        return (text, "UTF-8 BOM".to_string(), warnings);
    }
    if bytes.starts_with(&[0xFF, 0xFE]) {
        let u16s: Vec<u16> = bytes[2..]
            .as_chunks::<2>()
            .0
            .iter()
            .map(|c| u16::from_le_bytes([c[0], c[1]]))
            .collect();
        if !(bytes.len() - 2).is_multiple_of(2) {
            warnings.push("UTF-16LE 文件字节长度为奇数，末尾字节已忽略。".to_string());
        }
        return (
            String::from_utf16_lossy(&u16s),
            "UTF-16LE".to_string(),
            warnings,
        );
    }
    if bytes.starts_with(&[0xFE, 0xFF]) {
        let u16s: Vec<u16> = bytes[2..]
            .as_chunks::<2>()
            .0
            .iter()
            .map(|c| u16::from_be_bytes([c[0], c[1]]))
            .collect();
        if !(bytes.len() - 2).is_multiple_of(2) {
            warnings.push("UTF-16BE 文件字节长度为奇数，末尾字节已忽略。".to_string());
        }
        return (
            String::from_utf16_lossy(&u16s),
            "UTF-16BE".to_string(),
            warnings,
        );
    }
    if let Ok(s) = std::str::from_utf8(bytes) {
        return (s.to_string(), "UTF-8".to_string(), warnings);
    }
    let (decoded, _, had_errors) = GB18030.decode(bytes);
    if had_errors {
        warnings.push("文件不是标准 UTF-8，按 GBK 解码时部分字符已用替换字符显示。".to_string());
    }
    (decoded.into_owned(), "GBK".to_string(), warnings)
}

fn normalize_line_endings(text: &str) -> (String, String) {
    let line_ending = if text.contains("\r\n") {
        "CRLF"
    } else {
        "LF"
    };
    let normalized = text.replace("\r\n", "\n").replace('\r', "\n");
    (normalized, line_ending.to_string())
}

fn encode_markdown_text(
    content: &str,
    encoding: Option<&str>,
    line_ending: Option<&str>,
) -> Result<(Vec<u8>, Vec<String>), String> {
    let mut warnings = Vec::new();
    let normalized = content.replace("\r\n", "\n").replace('\r', "\n");
    let text = match line_ending.unwrap_or("LF") {
        "CRLF" => normalized.replace('\n', "\r\n"),
        "LF" => normalized,
        other => return Err(format!("不支持的换行符格式: {}", other)),
    };

    let bytes = match encoding.unwrap_or("UTF-8") {
        "UTF-8" => text.into_bytes(),
        "UTF-8 BOM" => {
            let mut out = Vec::with_capacity(text.len() + 3);
            out.extend_from_slice(&[0xEF, 0xBB, 0xBF]);
            out.extend_from_slice(text.as_bytes());
            out
        }
        "GBK" | "GB18030" => {
            let (encoded, _, had_errors) = GB18030.encode(&text);
            if had_errors {
                warnings.push(
                    "部分字符无法用 GBK 编码，已用 ? 代替；如需完整保留请切换为 UTF-8 保存。"
                        .to_string(),
                );
            }
            encoded.into_owned()
        }
        "UTF-16LE" => {
            let mut out = vec![0xFF, 0xFE];
            for u in text.encode_utf16() {
                out.extend_from_slice(&u.to_le_bytes());
            }
            out
        }
        "UTF-16BE" => {
            let mut out = vec![0xFE, 0xFF];
            for u in text.encode_utf16() {
                out.extend_from_slice(&u.to_be_bytes());
            }
            out
        }
        other => return Err(format!("不支持的 Markdown 编码: {}", other)),
    };

    if bytes.len() as u64 > MAX_MARKDOWN_BYTES {
        return Err(format!(
            "Markdown 文件内容超过 {} MB 上限，已中止保存。",
            MAX_MARKDOWN_BYTES / (1024 * 1024)
        ));
    }

    Ok((bytes, warnings))
}

fn open_markdown_inner(path_raw: String) -> Result<MarkdownDocumentData, String> {
    let path = validate_path_with_ext(&path_raw, &["md", "markdown"])?;
    check_existing_file(&path, MAX_MARKDOWN_BYTES)?;
    let bytes = fs::read(&path).map_err(|e| format!("读取 Markdown 文件失败: {}", e))?;
    let (decoded, encoding, warnings) = decode_markdown_bytes(&bytes);
    let (content, line_ending) = normalize_line_endings(&decoded);
    Ok(MarkdownDocumentData {
        path: Some(path.to_string_lossy().into_owned()),
        file_name: extract_file_name(&path),
        content,
        encoding,
        line_ending,
        file_modified_ms: file_modified_ms(&path),
        warnings,
    })
}

fn save_markdown_inner(req: SaveMarkdownRequest) -> Result<SaveResult, String> {
    let target = validate_path_with_ext(&req.target_path, &["md", "markdown"])?;
    check_not_externally_modified(&target, req.expected_modified_ms, req.force_overwrite)?;
    let (bytes, mut warnings) = encode_markdown_text(
        &req.content,
        req.encoding.as_deref(),
        req.line_ending.as_deref(),
    )?;

    let (mut tmp_guard, mut tmp_file) = TempFileGuard::create_next_to(&target, "md")?;
    tmp_file
        .write_all(&bytes)
        .map_err(|e| format!("写入 Markdown 文件失败: {}", e))?;
    tmp_file
        .sync_all()
        .map_err(|e| format!("同步 Markdown 文件失败: {}", e))?;
    drop(tmp_file);
    if let Some(w) = atomic_replace(&tmp_guard.path, &target)? {
        warnings.push(w);
    }
    tmp_guard.disarm();

    Ok(SaveResult {
        path: target.to_string_lossy().into_owned(),
        file_modified_ms: file_modified_ms(&target),
        warnings,
    })
}

#[tauri::command]
pub async fn open_markdown(path: String) -> Result<MarkdownDocumentData, String> {
    run_blocking(move || open_markdown_inner(path)).await
}

#[tauri::command]
pub async fn save_markdown(req: SaveMarkdownRequest) -> Result<SaveResult, String> {
    run_blocking(move || save_markdown_inner(req)).await
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::commands::common::unique_test_dir;

    #[test]
    fn markdown_utf8_roundtrip_and_crlf_preserved() {
        let dir = unique_test_dir("md_utf8");
        let path = dir.join("note.md");
        fs::write(&path, "# 标题\r\n\r\n正文内容\r\n").unwrap();

        let loaded = open_markdown_inner(path.to_string_lossy().into_owned()).expect("open md");
        assert_eq!(loaded.encoding, "UTF-8");
        assert_eq!(loaded.line_ending, "CRLF");
        assert_eq!(loaded.content, "# 标题\n\n正文内容\n");

        save_markdown_inner(SaveMarkdownRequest {
            target_path: path.to_string_lossy().into_owned(),
            content: "# 新标题\n\n修改后内容\n".to_string(),
            encoding: Some(loaded.encoding),
            line_ending: Some(loaded.line_ending),
            expected_modified_ms: loaded.file_modified_ms,
            force_overwrite: false,
        })
        .expect("save md");

        let raw = fs::read_to_string(&path).unwrap();
        assert_eq!(raw, "# 新标题\r\n\r\n修改后内容\r\n");
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn markdown_gbk_detection_and_roundtrip() {
        let dir = unique_test_dir("md_gbk");
        let path = dir.join("gbk.md");
        let (encoded, _, _) = GB18030.encode("# 中文标题\n内容");
        fs::write(&path, encoded.as_ref()).unwrap();

        let loaded = open_markdown_inner(path.to_string_lossy().into_owned()).expect("open gbk");
        assert_eq!(loaded.encoding, "GBK");
        assert_eq!(loaded.content, "# 中文标题\n内容");

        save_markdown_inner(SaveMarkdownRequest {
            target_path: path.to_string_lossy().into_owned(),
            content: "# 中文标题\n已更新".to_string(),
            encoding: Some("GBK".to_string()),
            line_ending: Some("LF".to_string()),
            expected_modified_ms: loaded.file_modified_ms,
            force_overwrite: false,
        })
        .expect("save gbk");

        let reopened = open_markdown_inner(path.to_string_lossy().into_owned()).expect("reopen");
        assert_eq!(reopened.encoding, "GBK");
        assert_eq!(reopened.content, "# 中文标题\n已更新");
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn markdown_rejects_external_modification_unless_forced() {
        let dir = unique_test_dir("md_conflict");
        let path = dir.join("conflict.md");
        fs::write(&path, "initial").unwrap();
        let loaded = open_markdown_inner(path.to_string_lossy().into_owned()).expect("open");

        let stale_ms = loaded.file_modified_ms.map(|m| m.saturating_sub(5000));
        let err = save_markdown_inner(SaveMarkdownRequest {
            target_path: path.to_string_lossy().into_owned(),
            content: "updated".to_string(),
            encoding: Some("UTF-8".to_string()),
            line_ending: Some("LF".to_string()),
            expected_modified_ms: stale_ms,
            force_overwrite: false,
        })
        .unwrap_err();
        assert!(err.starts_with("EXTERNAL_MODIFIED"), "got {}", err);

        save_markdown_inner(SaveMarkdownRequest {
            target_path: path.to_string_lossy().into_owned(),
            content: "updated".to_string(),
            encoding: Some("UTF-8".to_string()),
            line_ending: Some("LF".to_string()),
            expected_modified_ms: stale_ms,
            force_overwrite: true,
        })
        .expect("force save should succeed");
        assert_eq!(fs::read_to_string(&path).unwrap(), "updated");
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn markdown_rejects_disallowed_extension() {
        let dir = unique_test_dir("md_ext");
        let path = dir.join("bad.txt");
        fs::write(&path, "hello").unwrap();
        assert!(open_markdown_inner(path.to_string_lossy().into_owned()).is_err());
        assert!(save_markdown_inner(SaveMarkdownRequest {
            target_path: path.to_string_lossy().into_owned(),
            content: "hello".to_string(),
            encoding: None,
            line_ending: None,
            expected_modified_ms: None,
            force_overwrite: true,
        })
        .is_err());
        let _ = fs::remove_dir_all(&dir);
    }
}
