use std::path::PathBuf;
use std::sync::Mutex;

/// File passed on the command line (e.g. when a .docx is double-clicked).
struct StartupFile(Mutex<Option<String>>);

#[tauri::command]
fn startup_file(state: tauri::State<StartupFile>) -> Option<String> {
    // Hand it out once, so a reload doesn't reopen it.
    state.0.lock().ok()?.take()
}

/// Atomically replace `to` with `from` (used for safe saves: write temp, then swap).
#[tauri::command]
fn replace_file(from: String, to: String) -> Result<(), String> {
    std::fs::rename(&from, &to).map_err(|e| {
        let _ = std::fs::remove_file(&from);
        format!("Couldn't write {to}: {e}")
    })
}

fn file_arg() -> Option<String> {
    std::env::args_os()
        .skip(1)
        .map(PathBuf::from)
        .find(|p| {
            p.extension()
                .and_then(|e| e.to_str())
                .map(|e| matches!(e.to_ascii_lowercase().as_str(), "docx" | "docm"))
                .unwrap_or(false)
        })
        .map(|p| p.to_string_lossy().into_owned())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .plugin(tauri_plugin_opener::init())
        .manage(StartupFile(Mutex::new(file_arg())))
        .invoke_handler(tauri::generate_handler![startup_file, replace_file])
        .run(tauri::generate_context!())
        .expect("error while running Docs");
}
