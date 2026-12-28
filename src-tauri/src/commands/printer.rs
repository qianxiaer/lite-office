use crate::commands::common::{powershell_path, run_blocking, run_with_timeout};
use crate::models::PrinterInfo;
use serde::Deserialize;
use std::process::Command;
use std::time::Duration;

#[cfg(target_os = "windows")]
use std::os::windows::process::CommandExt;

#[cfg(target_os = "windows")]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

#[derive(Debug, Deserialize)]
struct WinPrinterRaw {
    #[serde(rename = "Name")]
    name: Option<String>,
    #[serde(rename = "Default")]
    default: Option<bool>,
    #[serde(rename = "WorkOffline")]
    work_offline: Option<bool>,
    #[serde(rename = "PrinterStatus")]
    printer_status: Option<u32>,
    #[serde(rename = "DriverName")]
    driver_name: Option<String>,
    #[serde(rename = "PortName")]
    port_name: Option<String>,
}

/// Unknown / missing status is reported as unknown — never as "ready".
fn format_printer_status(work_offline: bool, status_code: Option<u32>) -> String {
    if work_offline {
        return "脱机".to_string();
    }
    match status_code {
        Some(1) => "其他".to_string(),
        Some(2) => "未知".to_string(),
        Some(3) => "就绪".to_string(),
        Some(4) => "正在打印".to_string(),
        Some(5) => "预热中".to_string(),
        Some(6) => "已停止".to_string(),
        Some(7) => "脱机".to_string(),
        Some(code) => format!("未知（状态码 {}）", code),
        None => "未知".to_string(),
    }
}

fn list_printers_inner() -> Result<Vec<PrinterInfo>, String> {
    #[cfg(target_os = "windows")]
    {
        let script = "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; \
            $p = Get-CimInstance -ClassName Win32_Printer -ErrorAction Stop | \
            Select-Object Name,Default,WorkOffline,PrinterStatus,DriverName,PortName; \
            if ($null -eq $p) { '[]' } else { @($p) | ConvertTo-Json -Compress }";

        let mut cmd = Command::new(powershell_path());
        cmd.args(["-NoProfile", "-NonInteractive", "-Command", script])
            .creation_flags(CREATE_NO_WINDOW);

        // Errors are reported to the user, not swallowed as "no printers".
        let output = run_with_timeout(cmd, Duration::from_secs(30))
            .map_err(|e| format!("查询打印机失败: {}", e))?;
        if !output.success {
            let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
            return Err(if stderr.is_empty() {
                format!("查询打印机失败（退出码 {:?}）", output.code)
            } else {
                format!("查询打印机失败: {}", stderr)
            });
        }

        let text = String::from_utf8_lossy(&output.stdout).trim().to_string();
        if text.is_empty() || text == "[]" {
            return Ok(Vec::new());
        }

        let raws: Vec<WinPrinterRaw> = if text.starts_with('[') {
            serde_json::from_str(&text).map_err(|e| format!("解析打印机列表失败: {}", e))?
        } else if text.starts_with('{') {
            vec![serde_json::from_str::<WinPrinterRaw>(&text)
                .map_err(|e| format!("解析打印机列表失败: {}", e))?]
        } else {
            return Err("解析打印机列表失败：输出格式异常".to_string());
        };

        let mut printers: Vec<PrinterInfo> = raws
            .into_iter()
            .filter_map(|raw| {
                let name = raw.name?;
                if name.trim().is_empty() {
                    return None;
                }
                Some(PrinterInfo {
                    name,
                    is_default: raw.default.unwrap_or(false),
                    status: format_printer_status(
                        raw.work_offline.unwrap_or(false),
                        raw.printer_status,
                    ),
                    driver_name: raw.driver_name,
                    port_name: raw.port_name,
                })
            })
            .collect();

        printers.sort_by(|a, b| b.is_default.cmp(&a.is_default).then_with(|| a.name.cmp(&b.name)));
        Ok(printers)
    }

    #[cfg(not(target_os = "windows"))]
    {
        Err("打印机查询仅支持 Windows".to_string())
    }
}

#[tauri::command]
pub async fn list_printers() -> Result<Vec<PrinterInfo>, String> {
    run_blocking(list_printers_inner).await
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unknown_status_is_not_ready() {
        assert_eq!(format_printer_status(false, None), "未知");
        assert_eq!(format_printer_status(false, Some(99)), "未知（状态码 99）");
        assert_eq!(format_printer_status(false, Some(3)), "就绪");
        assert_eq!(format_printer_status(true, Some(3)), "脱机");
    }

    #[test]
    fn list_printers_reports_platform() {
        let res = list_printers_inner();
        #[cfg(not(target_os = "windows"))]
        assert!(res.is_err());
        #[cfg(target_os = "windows")]
        let _ = res; // depends on the machine, must not panic
    }
}
