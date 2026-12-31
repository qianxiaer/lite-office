use std::sync::Mutex;

mod commands;
mod models;

pub struct LaunchFilesState(pub Mutex<Vec<String>>);

#[tauri::command]
fn get_launch_files(state: tauri::State<'_, LaunchFilesState>) -> Vec<String> {
    let mut guard = match state.0.lock() {
        Ok(g) => g,
        Err(e) => e.into_inner(),
    };
    let files = guard.clone();
    guard.clear();
    files
}

fn collect_launch_files() -> Vec<String> {
    let mut files = Vec::new();
    let mut args = std::env::args().skip(1);
    while let Some(arg) = args.next() {
        if arg == "--wait-pid" {
            let _ = args.next();
            continue;
        }
        if arg.starts_with("--wait-pid=") {
            continue;
        }
        // A relative path from a terminal launch (`lite-office a.xlsx`)
        // resolves against the working directory; file-association and
        // drag-drop paths are already absolute. UNC/device forms are
        // left for validation to reject.
        let resolved = if std::path::Path::new(&arg).is_relative()
            && !arg.starts_with("\\\\")
            && !arg.starts_with("//")
        {
            std::env::current_dir()
                .map(|cwd| cwd.join(&arg).to_string_lossy().into_owned())
                .unwrap_or_else(|_| arg.clone())
        } else {
            arg.clone()
        };
        // Same validation as the open commands: absolute local path,
        // no UNC/device paths, supported extension, existing file.
        if let Ok(path) = commands::common::validate_path_with_ext(
            &resolved,
            &["xlsx", "xlsm", "xls", "csv", "docx", "doc", "pptx", "ppt", "md", "markdown"],
        ) {
            if path.is_file() {
                files.push(path.to_string_lossy().into_owned());
            }
        }
    }
    files
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let wait_pid = commands::updater::parse_wait_pid_from_args();
    commands::updater::spawn_post_update_cleanup(wait_pid);
    let initial_files = collect_launch_files();

    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .manage(LaunchFilesState(Mutex::new(initial_files)))
        .manage(commands::updater::UpdaterState::default())
        .invoke_handler(tauri::generate_handler![
            get_launch_files,
            commands::common::list_system_fonts,
            commands::common::filter_existing_paths,
            commands::excel::open_spreadsheet,
            commands::excel::save_spreadsheet,
            commands::excel::create_spreadsheet,
            commands::word::open_word,
            commands::word::patch_docx_blocks,
            commands::word::create_docx,
            commands::ppt::open_ppt,
            commands::ppt_writer::save_pptx,
            commands::ppt_writer::read_ppt_image,
            commands::markdown::open_markdown,
            commands::markdown::save_markdown,
            commands::printer::list_printers,
            commands::printer::print_current_webview,
            commands::assoc::get_association_status,
            commands::assoc::register_file_associations,
            commands::assoc::unregister_file_associations,
            commands::assoc::open_default_apps_settings,
            commands::updater::get_app_version,
            commands::updater::check_for_updates,
            commands::updater::download_update,
            commands::updater::cancel_update_download,
            commands::updater::apply_update_and_restart,
        ])
        .run(tauri::generate_context!())
        .expect("error while running LiteOffice");
}
