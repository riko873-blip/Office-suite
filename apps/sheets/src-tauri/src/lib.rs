use std::path::PathBuf;
use std::sync::Mutex;

use serde::Deserialize;
use tauri::http::{header, Request, Response, StatusCode};
use tauri::{AppHandle, Manager, Runtime, UriSchemeResponder};
use tauri_plugin_dialog::{DialogExt, MessageDialogButtons, MessageDialogKind, MessageDialogResult};
use tauri_plugin_fs::{FsExt, OpenOptions};

/// File passed on the command line (e.g. when an .xlsx is double-clicked).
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
                .map(|e| matches!(e.to_ascii_lowercase().as_str(), "xlsx" | "xlsm" | "csv"))
                .unwrap_or(false)
        })
        .map(|p| p.to_string_lossy().into_owned())
}

// ---- Synchronous host services for VBA ----------------------------------------------
//
// VBA runs synchronously in the page, so MsgBox, GetOpenFilename and file access are
// served over a custom protocol that the page calls with a *synchronous* XMLHttpRequest.
// The page's script thread waits while the native dialog is up; the handler below runs
// the blocking dialog on its own thread so the app's UI thread stays free.

#[derive(Deserialize)]
struct Filter {
    name: String,
    extensions: Vec<String>,
}

#[derive(Deserialize, Default)]
#[serde(default)]
struct DialogReq {
    title: String,
    prompt: String,
    buttons: i64,
    default_path: String,
    filters: Vec<Filter>,
    path: String,
}

fn reply(responder: UriSchemeResponder, status: StatusCode, body: Vec<u8>) {
    let res = Response::builder()
        .status(status)
        .header(header::ACCESS_CONTROL_ALLOW_ORIGIN, "*")
        .header(header::ACCESS_CONTROL_ALLOW_HEADERS, "*")
        .header(header::ACCESS_CONTROL_ALLOW_METHODS, "GET, POST, OPTIONS")
        .header(header::CONTENT_TYPE, "application/octet-stream")
        .body(body)
        .unwrap();
    responder.respond(res);
}

fn query_param(req: &Request<Vec<u8>>, key: &str) -> String {
    req.uri()
        .query()
        .unwrap_or("")
        .split('&')
        .filter_map(|kv| kv.split_once('='))
        .find(|(k, _)| *k == key)
        .map(|(_, v)| percent_decode(v))
        .unwrap_or_default()
}

fn percent_decode(s: &str) -> String {
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        if b[i] == b'%' && i + 2 < b.len() {
            if let Some(v) = std::str::from_utf8(&b[i + 1..i + 3]).ok().and_then(|h| u8::from_str_radix(h, 16).ok()) {
                out.push(v);
                i += 3;
                continue;
            }
        }
        out.push(if b[i] == b'+' { b' ' } else { b[i] });
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// VBA MsgBox -> native dialog. Returns the VBA button constant (vbOK=1 ... vbNo=7).
fn msgbox<R: Runtime>(app: &AppHandle<R>, req: &DialogReq) -> i64 {
    let style = req.buttons & 7;
    let icon = req.buttons & 0x70;
    let kind = match icon {
        16 => MessageDialogKind::Error,
        32 | 48 => MessageDialogKind::Warning,
        _ => MessageDialogKind::Info,
    };
    let buttons = match style {
        1 => MessageDialogButtons::OkCancel,
        2 => MessageDialogButtons::YesNoCancelCustom("Abort".into(), "Retry".into(), "Ignore".into()),
        3 => MessageDialogButtons::YesNoCancel,
        4 => MessageDialogButtons::YesNo,
        5 => MessageDialogButtons::OkCancelCustom("Retry".into(), "Cancel".into()),
        _ => MessageDialogButtons::Ok,
    };
    let title = if req.title.is_empty() { "Sheets".to_string() } else { req.title.clone() };
    #[allow(unused_mut)]
    let mut builder = app.dialog().message(req.prompt.clone()).title(title).kind(kind).buttons(buttons);
    #[cfg(desktop)]
    if let Some(w) = app.get_webview_window("main") {
        builder = builder.parent(&w);
    }
    let result = builder.blocking_show_with_result();
    match (style, result) {
        (2, MessageDialogResult::Yes) => 3,
        (2, MessageDialogResult::No) => 4,
        (2, MessageDialogResult::Cancel) => 5,
        (2, MessageDialogResult::Custom(s)) => match s.as_str() {
            "Abort" => 3,
            "Retry" => 4,
            _ => 5,
        },
        (5, MessageDialogResult::Ok) => 4,
        (5, MessageDialogResult::Custom(s)) if s == "Retry" => 4,
        (5, _) => 2,
        (_, MessageDialogResult::Ok) => 1,
        (_, MessageDialogResult::Yes) => 6,
        (_, MessageDialogResult::No) => 7,
        (_, MessageDialogResult::Cancel) => {
            if style == 0 {
                1
            } else if style == 4 {
                7
            } else {
                2
            }
        }
        (_, MessageDialogResult::Custom(s)) => match s.as_str() {
            "Yes" => 6,
            "No" => 7,
            "Cancel" => 2,
            _ => 1,
        },
    }
}

fn file_dialog<R: Runtime>(app: &AppHandle<R>, req: &DialogReq, save: bool) -> Option<String> {
    let mut d = app.dialog().file();
    if !req.title.is_empty() {
        d = d.set_title(req.title.clone());
    }
    for f in &req.filters {
        let exts: Vec<&str> = f.extensions.iter().map(|s| s.as_str()).collect();
        d = d.add_filter(f.name.clone(), &exts);
    }
    #[cfg(desktop)]
    if let Some(w) = app.get_webview_window("main") {
        d = d.set_parent(&w);
    }
    let picked = if save {
        if !req.default_path.is_empty() {
            let p = PathBuf::from(&req.default_path);
            if let Some(name) = p.file_name() {
                d = d.set_file_name(name.to_string_lossy().into_owned());
            }
            if let Some(dir) = p.parent().filter(|d| d.is_dir()) {
                d = d.set_directory(dir);
            }
        }
        d.blocking_save_file()
    } else {
        d.blocking_pick_file()
    };
    picked.map(|p| p.to_string())
}

fn read_file<R: Runtime>(app: &AppHandle<R>, path: &str) -> std::io::Result<Vec<u8>> {
    #[cfg(target_os = "android")]
    if path.starts_with("content:") {
        let url = tauri::Url::parse(path).map_err(|e| std::io::Error::new(std::io::ErrorKind::InvalidInput, e))?;
        return app.fs().read(url);
    }
    app.fs().read(PathBuf::from(path))
}

fn write_file<R: Runtime>(app: &AppHandle<R>, path: &str, data: &[u8]) -> std::io::Result<()> {
    use std::io::Write;
    let mut opts = OpenOptions::new();
    opts.write(true).create(true).truncate(true);
    #[cfg(target_os = "android")]
    if path.starts_with("content:") {
        let url = tauri::Url::parse(path).map_err(|e| std::io::Error::new(std::io::ErrorKind::InvalidInput, e))?;
        return app.fs().open(url, opts)?.write_all(data);
    }
    let _ = app; // desktop writes go straight to disk
    let mut f = std::fs::OpenOptions::new().write(true).create(true).truncate(true).open(path)?;
    f.write_all(data)
}

fn handle_host<R: Runtime>(app: AppHandle<R>, req: Request<Vec<u8>>, responder: UriSchemeResponder) {
    if req.method() == "OPTIONS" {
        return reply(responder, StatusCode::NO_CONTENT, Vec::new());
    }
    let cmd = req.uri().path().trim_start_matches('/').to_string();
    std::thread::spawn(move || {
        let json = || serde_json::from_slice::<DialogReq>(req.body()).unwrap_or_default();
        match cmd.as_str() {
            "msgbox" => {
                let r = msgbox(&app, &json());
                reply(responder, StatusCode::OK, r.to_string().into_bytes())
            }
            "open" | "save" => match file_dialog(&app, &json(), cmd == "save") {
                Some(p) => reply(responder, StatusCode::OK, p.into_bytes()),
                None => reply(responder, StatusCode::OK, Vec::new()),
            },
            "read" => match read_file(&app, &json().path) {
                Ok(bytes) => reply(responder, StatusCode::OK, bytes),
                Err(e) => reply(responder, StatusCode::INTERNAL_SERVER_ERROR, e.to_string().into_bytes()),
            },
            "write" => {
                let path = query_param(&req, "path");
                match write_file(&app, &path, req.body()) {
                    Ok(()) => reply(responder, StatusCode::OK, Vec::new()),
                    Err(e) => reply(responder, StatusCode::INTERNAL_SERVER_ERROR, e.to_string().into_bytes()),
                }
            }
            "exists" => {
                let p = json().path;
                reply(responder, StatusCode::OK, if PathBuf::from(&p).exists() { b"1".to_vec() } else { b"0".to_vec() })
            }
            _ => reply(responder, StatusCode::NOT_FOUND, b"unknown command".to_vec()),
        }
    });
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .manage(StartupFile(Mutex::new(file_arg())))
        .register_asynchronous_uri_scheme_protocol("vbahost", |ctx, req, responder| {
            handle_host(ctx.app_handle().clone(), req, responder)
        })
        .invoke_handler(tauri::generate_handler![startup_file, replace_file])
        .run(tauri::generate_context!())
        .expect("error while running Sheets");
}
