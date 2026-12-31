use crate::commands::common::{powershell_path, run_blocking, run_with_timeout, validate_path_with_ext};
use crate::models::{DirectPrintRequest, DirectPrintResult, PrinterInfo};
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

fn paper_size_inches(paper: Option<&str>) -> (f64, f64) {
    match paper.map(|s| s.trim().to_ascii_lowercase()).as_deref() {
        Some("a5") => (148.0 / 25.4, 210.0 / 25.4),
        Some("a3") => (297.0 / 25.4, 420.0 / 25.4),
        Some("letter") => (8.5, 11.0),
        _ => (210.0 / 25.4, 297.0 / 25.4),
    }
}

fn mm_to_clamped_inches(mm: Option<f64>, default_mm: f64) -> f64 {
    let val = mm.filter(|v| v.is_finite() && *v >= 0.0).unwrap_or(default_mm);
    (val / 25.4).clamp(0.0, 3.0)
}

fn clamp_copies(copies: Option<u32>) -> i32 {
    copies.unwrap_or(1).clamp(1, 99) as i32
}

fn sanitize_page_ranges(raw: Option<&str>) -> Option<String> {
    let s: String = raw
        .unwrap_or("")
        .chars()
        .filter(|c| !c.is_whitespace())
        .collect();
    if s.is_empty() {
        return None;
    }
    if s.chars().all(|c| c.is_ascii_digit() || c == '-' || c == ',') {
        Some(s)
    } else {
        None
    }
}

#[tauri::command]
pub async fn print_current_webview(
    window: tauri::WebviewWindow,
    req: DirectPrintRequest,
) -> Result<DirectPrintResult, String> {
    let validated_pdf = match req
        .pdf_output_path
        .as_deref()
        .map(str::trim)
        .filter(|s| !s.is_empty())
    {
        Some(p) => Some(
            validate_path_with_ext(p, &["pdf"])?
                .to_string_lossy()
                .into_owned(),
        ),
        None => None,
    };

    #[cfg(target_os = "windows")]
    {
        use std::sync::mpsc;
        use webview2_com::Microsoft::Web::WebView2::Win32::{
            ICoreWebView2Environment6, ICoreWebView2PrintSettings2, ICoreWebView2_16,
            ICoreWebView2_7, COREWEBVIEW2_PRINT_COLOR_MODE_COLOR,
            COREWEBVIEW2_PRINT_COLOR_MODE_DEFAULT, COREWEBVIEW2_PRINT_COLOR_MODE_GRAYSCALE,
            COREWEBVIEW2_PRINT_DUPLEX_DEFAULT, COREWEBVIEW2_PRINT_DUPLEX_ONE_SIDED,
            COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_LONG_EDGE,
            COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_SHORT_EDGE,
            COREWEBVIEW2_PRINT_ORIENTATION_LANDSCAPE, COREWEBVIEW2_PRINT_ORIENTATION_PORTRAIT,
            COREWEBVIEW2_PRINT_STATUS_PRINTER_UNAVAILABLE, COREWEBVIEW2_PRINT_STATUS_SUCCEEDED,
        };
        use webview2_com::{PrintCompletedHandler, PrintToPdfCompletedHandler};
        use windows_core::{Interface, HSTRING};

        let copies = clamp_copies(req.copies);
        let (page_w, page_h) = paper_size_inches(req.paper_size.as_deref());
        let is_landscape = req
            .orientation
            .as_deref()
            .is_some_and(|o| o.eq_ignore_ascii_case("landscape"));
        let margin_top = mm_to_clamped_inches(req.margin_top_mm, 14.0);
        let margin_right = mm_to_clamped_inches(req.margin_right_mm, 14.0);
        let margin_bottom = mm_to_clamped_inches(req.margin_bottom_mm, 14.0);
        let margin_left = mm_to_clamped_inches(req.margin_left_mm, 14.0);
        let printer_name = req
            .printer_name
            .as_deref()
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .map(|s| s.to_string());
        let page_ranges = sanitize_page_ranges(req.page_ranges.as_deref());
        let color_mode = match req.color_mode.as_deref() {
            Some("color") => COREWEBVIEW2_PRINT_COLOR_MODE_COLOR,
            Some("grayscale") => COREWEBVIEW2_PRINT_COLOR_MODE_GRAYSCALE,
            _ => COREWEBVIEW2_PRINT_COLOR_MODE_DEFAULT,
        };
        let duplex = match req.duplex.as_deref() {
            Some("one_sided") => COREWEBVIEW2_PRINT_DUPLEX_ONE_SIDED,
            Some("long_edge") => COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_LONG_EDGE,
            Some("short_edge") => COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_SHORT_EDGE,
            _ => COREWEBVIEW2_PRINT_DUPLEX_DEFAULT,
        };

        let (tx, rx) = mpsc::channel::<Result<DirectPrintResult, String>>();
        let tx_dispatch = tx.clone();

        window
            .with_webview(move |wv| {
                let send_err = |msg: String| {
                    let _ = tx_dispatch.send(Err(msg));
                };

                unsafe {
                    let env6: ICoreWebView2Environment6 = match wv.environment().cast() {
                        Ok(v) => v,
                        Err(e) => {
                            send_err(format!("当前系统 WebView2 版本不支持打印设置接口 ({})，请改用“系统打印窗口”。", e));
                            return;
                        }
                    };
                    let settings = match env6.CreatePrintSettings() {
                        Ok(s) => s,
                        Err(e) => {
                            send_err(format!("创建打印配置失败: {}", e));
                            return;
                        }
                    };

                    let orientation = if is_landscape {
                        COREWEBVIEW2_PRINT_ORIENTATION_LANDSCAPE
                    } else {
                        COREWEBVIEW2_PRINT_ORIENTATION_PORTRAIT
                    };
                    let _ = settings.SetOrientation(orientation);
                    let _ = settings.SetPageWidth(page_w);
                    let _ = settings.SetPageHeight(page_h);
                    let _ = settings.SetMarginTop(margin_top);
                    let _ = settings.SetMarginRight(margin_right);
                    let _ = settings.SetMarginBottom(margin_bottom);
                    let _ = settings.SetMarginLeft(margin_left);
                    let _ = settings.SetScaleFactor(1.0);
                    let _ = settings.SetShouldPrintBackgrounds(true);
                    let _ = settings.SetShouldPrintHeaderAndFooter(false);

                    if let Ok(settings2) = settings.cast::<ICoreWebView2PrintSettings2>() {
                        if validated_pdf.is_none() {
                            if let Some(ref pname) = printer_name {
                                let _ = settings2.SetPrinterName(&HSTRING::from(pname.as_str()));
                            }
                        }
                        let _ = settings2.SetCopies(copies);
                        if let Some(ref ranges) = page_ranges {
                            let _ = settings2.SetPageRanges(&HSTRING::from(ranges.as_str()));
                        }
                        let _ = settings2.SetColorMode(color_mode);
                        let _ = settings2.SetDuplex(duplex);
                    }

                    let core2 = match wv.controller().CoreWebView2() {
                        Ok(c) => c,
                        Err(e) => {
                            send_err(format!("获取 WebView2 内核失败: {}", e));
                            return;
                        }
                    };

                    if let Some(pdf_path) = validated_pdf {
                        let core7: ICoreWebView2_7 = match core2.cast() {
                            Ok(c) => c,
                            Err(e) => {
                                send_err(format!("当前系统 WebView2 不支持导出 PDF ({})，请改用“系统打印窗口”。", e));
                                return;
                            }
                        };
                        let pdf_target = pdf_path.clone();
                        let tx_pdf = tx_dispatch.clone();
                        let handler = PrintToPdfCompletedHandler::create(Box::new(move |res, ok| {
                            let outcome = match res {
                                Ok(()) if ok => Ok(DirectPrintResult {
                                    mode: "pdf".to_string(),
                                    target: pdf_target.clone(),
                                    copies: 1,
                                }),
                                Ok(()) => Err("导出 PDF 失败：WebView2 未生成输出文件，请检查路径权限。".to_string()),
                                Err(e) => Err(format!("导出 PDF 失败: {}", e)),
                            };
                            let _ = tx_pdf.send(outcome);
                            Ok(())
                        }));
                        if let Err(e) = core7.PrintToPdf(&HSTRING::from(pdf_path.as_str()), &settings, &handler) {
                            send_err(format!("发起 PDF 导出失败: {}", e));
                        }
                    } else {
                        let core16: ICoreWebView2_16 = match core2.cast() {
                            Ok(c) => c,
                            Err(e) => {
                                send_err(format!("当前系统 WebView2 版本不支持静默直接打印 ({})，请点击“系统打印窗口”。", e));
                                return;
                            }
                        };
                        let target_name = printer_name.unwrap_or_else(|| "默认打印机".to_string());
                        let copies_u32 = copies as u32;
                        let tx_print = tx_dispatch.clone();
                        let handler = PrintCompletedHandler::create(Box::new(move |res, status| {
                            let outcome = match res {
                                Ok(()) if status == COREWEBVIEW2_PRINT_STATUS_SUCCEEDED => {
                                    Ok(DirectPrintResult {
                                        mode: "printer".to_string(),
                                        target: target_name.clone(),
                                        copies: copies_u32,
                                    })
                                }
                                Ok(()) if status == COREWEBVIEW2_PRINT_STATUS_PRINTER_UNAVAILABLE => {
                                    Err(format!(
                                        "打印机“{}”不可用或已脱机，请检查连接或切换打印机 / 使用“系统打印窗口”。",
                                        target_name
                                    ))
                                }
                                Ok(()) => Err(format!(
                                    "发送到“{}”失败（WebView2 打印状态 {}），请检查打印机状态或改用“系统打印窗口”。",
                                    target_name, status.0
                                )),
                                Err(e) => Err(format!("直接打印失败: {}", e)),
                            };
                            let _ = tx_print.send(outcome);
                            Ok(())
                        }));
                        if let Err(e) = core16.Print(&settings, &handler) {
                            send_err(format!("提交打印任务失败: {}", e));
                        }
                    }
                }
            })
            .map_err(|e| format!("调度打印任务失败: {}", e))?;

        run_blocking(move || {
            rx.recv_timeout(Duration::from_secs(60))
                .map_err(|_| "等待打印机响应超时，请检查打印机队列或改用“系统打印窗口”。".to_string())?
        })
        .await
    }

    #[cfg(not(target_os = "windows"))]
    {
        let _ = (window, req, validated_pdf);
        Err("静默直接打印仅支持 Windows，请使用“系统打印窗口”。".to_string())
    }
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

    #[test]
    fn direct_print_helpers_clamp_and_sanitize() {
        let (a4_w, a4_h) = paper_size_inches(Some("A4"));
        assert!((a4_w - 210.0 / 25.4).abs() < 1e-6);
        assert!((a4_h - 297.0 / 25.4).abs() < 1e-6);
        assert_eq!(paper_size_inches(Some("Letter")), (8.5, 11.0));
        assert!((mm_to_clamped_inches(Some(14.0), 14.0) - 14.0 / 25.4).abs() < 1e-6);
        assert_eq!(mm_to_clamped_inches(Some(-5.0), 10.0), 10.0 / 25.4);
        assert_eq!(mm_to_clamped_inches(Some(500.0), 10.0), 3.0);
        assert_eq!(clamp_copies(Some(0)), 1);
        assert_eq!(clamp_copies(Some(200)), 99);
        assert_eq!(clamp_copies(Some(3)), 3);
        assert_eq!(sanitize_page_ranges(Some(" 1-3, 5 ")).as_deref(), Some("1-3,5"));
        assert_eq!(sanitize_page_ranges(Some("1;drop")).as_deref(), None);
    }
}
