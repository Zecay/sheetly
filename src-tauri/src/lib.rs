use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;
use tauri::{ipc::Response, Manager};

/// A file the OS asked us to open (macOS "Open with" / double-click sends it as an event, not as an argument).
#[derive(Default)]
struct PendingOpen {
    file: Mutex<Option<String>>,
    args_used: AtomicBool,
}

fn is_sheet(p: &str) -> bool {
    let l = p.to_lowercase();
    [".xlsx", ".csv", ".sheetly", ".ods", ".xls", ".tsv"].iter().any(|e| l.ends_with(e))
}

/// Every window of Sheetly is its own process with its own recovery file, recovery-<id>.json. Next to it is a
/// lock file that stays locked while that process lives, so a crashed window's file can be told from one in use.
#[derive(Default)]
struct Recovery {
    own: Mutex<Option<String>>,
    locks: Mutex<Vec<std::fs::File>>,
}

fn lock_name(json: &str) -> String {
    format!("{}.lock", json.trim_end_matches(".json"))
}

fn take_lock(path: &std::path::Path) -> Option<std::fs::File> {
    let f = std::fs::OpenOptions::new().create(true).truncate(false).write(true).open(path).ok()?;
    f.try_lock().ok()?;
    Some(f)
}

/// The name of this window's recovery file.
#[tauri::command]
fn recovery_own(app: tauri::AppHandle, state: tauri::State<'_, Recovery>) -> Result<String, String> {
    let mut own = state.own.lock().map_err(|e| e.to_string())?;
    if let Some(n) = own.as_ref() {
        return Ok(n.clone());
    }
    let ms = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_millis()).unwrap_or(0);
    let name = format!("recovery-{}-{}.json", ms, std::process::id());
    let lock = take_lock(&data_file(&app, &lock_name(&name))?).ok_or("no lock")?;
    state.locks.lock().map_err(|e| e.to_string())?.push(lock);
    *own = Some(name.clone());
    Ok(name)
}

/// Recovery files of windows that are gone, newest first.
#[tauri::command]
fn recovery_left(app: tauri::AppHandle) -> Result<Vec<String>, String> {
    let dir = data_file(&app, "x")?.with_file_name("");
    let mut found = Vec::new();
    for e in std::fs::read_dir(&dir).map_err(|e| e.to_string())?.flatten() {
        let name = e.file_name().to_string_lossy().into_owned();
        let age = e.metadata().ok().and_then(|m| m.modified().ok());
        if name == "recovery.json" {
            found.push((age, name)); // from an older version
        } else if name.starts_with("recovery-") && name.ends_with(".json") {
            let lock = dir.join(lock_name(&name));
            if !lock.exists() || take_lock(&lock).is_some() {
                found.push((age, name));
            }
        } else if name.starts_with("recovery-") && name.ends_with(".lock") {
            // left by a crash that had nothing to recover
            let old = age.and_then(|t| t.elapsed().ok()).is_some_and(|d| d.as_secs() > 60);
            let json = format!("{}.json", name.trim_end_matches(".lock"));
            if old && !dir.join(json).exists() && take_lock(&e.path()).is_some() {
                let _ = std::fs::remove_file(e.path());
            }
        }
    }
    found.sort_by(|a, b| b.cmp(a));
    Ok(found.into_iter().map(|(_, n)| n).collect())
}

/// Take over a file from recovery_left, so that two windows never offer the same one.
#[tauri::command]
fn recovery_claim(app: tauri::AppHandle, state: tauri::State<'_, Recovery>, name: String) -> Result<bool, String> {
    let json = data_file(&app, &name)?;
    let Some(lock) = take_lock(&data_file(&app, &lock_name(&name))?) else {
        return Ok(false);
    };
    state.locks.lock().map_err(|e| e.to_string())?.push(lock);
    Ok(json.exists())
}

fn data_file(app: &tauri::AppHandle, name: &str) -> Result<PathBuf, String> {
    // Only plain file names are allowed in the app data folder.
    if name.is_empty() || name.contains('/') || name.contains('\\') || name.contains("..") {
        return Err("bad name".into());
    }
    let dir = app.path().app_data_dir().map_err(|e| e.to_string())?;
    std::fs::create_dir_all(&dir).map_err(|e| e.to_string())?;
    Ok(dir.join(name))
}

const MAX_READ_BYTES: u64 = 256 * 1024 * 1024;

fn read_limited(path: &std::path::Path) -> Result<Vec<u8>, String> {
    let len = std::fs::metadata(path).map_err(|e| e.to_string())?.len();
    if len > MAX_READ_BYTES {
        return Err("File is too large to open (over 256 MB)".into());
    }
    std::fs::read(path).map_err(|e| e.to_string())
}

/// Write to a temp file in the same folder, then rename over the target (atomic save).
fn write_atomic(path: &std::path::Path, bytes: &[u8]) -> Result<(), String> {
    let mut tmp_name = path
        .file_name()
        .ok_or("bad path")?
        .to_os_string();
    tmp_name.push(".sheetly-tmp");
    let tmp = path.with_file_name(tmp_name);
    if let Err(e) = std::fs::write(&tmp, bytes) {
        let _ = std::fs::remove_file(&tmp);
        return Err(e.to_string());
    }
    if let Err(e) = std::fs::rename(&tmp, path) {
        let _ = std::fs::remove_file(&tmp);
        return Err(e.to_string());
    }
    Ok(())
}

#[tauri::command]
fn read_file(path: String) -> Result<Response, String> {
    read_limited(std::path::Path::new(&path)).map(Response::new)
}

#[tauri::command]
fn write_file(request: tauri::ipc::Request<'_>) -> Result<(), String> {
    let path = request
        .headers()
        .get("path")
        .and_then(|v| v.to_str().ok())
        .ok_or("missing path")?
        .to_string();
    let path = urldecode(&path);
    match request.body() {
        tauri::ipc::InvokeBody::Raw(bytes) => write_atomic(std::path::Path::new(&path), bytes),
        _ => Err("expected raw body".into()),
    }
}

#[tauri::command]
fn data_read(app: tauri::AppHandle, name: String) -> Result<Response, String> {
    let p = data_file(&app, &name)?;
    read_limited(&p).map(Response::new)
}

#[tauri::command]
fn data_write(app: tauri::AppHandle, request: tauri::ipc::Request<'_>) -> Result<(), String> {
    let name = request
        .headers()
        .get("name")
        .and_then(|v| v.to_str().ok())
        .ok_or("missing name")?
        .to_string();
    let p = data_file(&app, &name)?;
    match request.body() {
        tauri::ipc::InvokeBody::Raw(bytes) => write_atomic(&p, bytes),
        _ => Err("expected raw body".into()),
    }
}

#[tauri::command]
fn data_delete(app: tauri::AppHandle, name: String) -> Result<(), String> {
    let p = data_file(&app, &name)?;
    let own = app.state::<Recovery>().own.lock().ok().and_then(|o| o.clone());
    if name.starts_with("recovery") && own.as_deref() != Some(name.as_str()) {
        let _ = std::fs::remove_file(p.with_file_name(lock_name(&name)));
    }
    if p.exists() {
        std::fs::remove_file(p).map_err(|e| e.to_string())?;
    }
    Ok(())
}

#[tauri::command]
fn data_exists(app: tauri::AppHandle, name: String) -> Result<bool, String> {
    Ok(data_file(&app, &name)?.exists())
}

#[tauri::command]
fn path_exists(path: String) -> bool {
    std::path::Path::new(&path).is_file()
}

/// The next file to open: one the OS sent with an "open file" event (macOS), else, the first time only,
/// a spreadsheet path from the command line ("Open with Sheetly" on Windows and Linux).
#[tauri::command]
fn cli_file(state: tauri::State<'_, PendingOpen>) -> Option<String> {
    if let Some(f) = state.file.lock().ok().and_then(|mut g| g.take()) {
        return Some(f);
    }
    if state.args_used.swap(true, Ordering::SeqCst) {
        return None;
    }
    std::env::args().skip(1).find(|a| is_sheet(a))
}

/// Hand a web or mail link to the system's default program. Nothing else is accepted, so a spreadsheet
/// from someone else cannot start programs or open local files.
#[tauri::command]
fn open_url(url: String) -> Result<(), String> {
    let low = url.to_ascii_lowercase();
    let known = low.starts_with("https://") || low.starts_with("http://") || low.starts_with("mailto:");
    if !known || url.len() > 2000 || url.chars().any(|c| c.is_whitespace() || c.is_control() || matches!(c, '"' | '<' | '>')) {
        return Err("Only web and email links can be opened.".into());
    }
    #[cfg(target_os = "windows")]
    let mut cmd = {
        let mut c = std::process::Command::new("rundll32.exe");
        c.arg("url.dll,FileProtocolHandler");
        c
    };
    #[cfg(target_os = "macos")]
    let mut cmd = std::process::Command::new("open");
    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    let mut cmd = std::process::Command::new("xdg-open");
    cmd.arg(&url).spawn().map(|_| ()).map_err(|e| e.to_string())
}

fn urldecode(s: &str) -> String {
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        if b[i] == b'%' && i + 2 < b.len() {
            if let Ok(v) = u8::from_str_radix(&s[i + 1..i + 3], 16) {
                out.push(v);
                i += 3;
                continue;
            }
        }
        out.push(b[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let app = tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .manage(PendingOpen::default())
        .manage(Recovery::default())
        .invoke_handler(tauri::generate_handler![
            read_file, write_file, data_read, data_write, data_delete, data_exists, path_exists, cli_file, open_url,
            recovery_own, recovery_left, recovery_claim
        ])
        .build(tauri::generate_context!())
        .expect("error while running Sheetly");
    app.run(|_handle, _event| {
        if let tauri::RunEvent::Exit = _event {
            let r = _handle.state::<Recovery>();
            let own = r.own.lock().ok().and_then(|mut o| o.take());
            if let (Some(name), Ok(mut locks)) = (own, r.locks.lock()) {
                locks.clear();
                if let Ok(p) = data_file(_handle, &lock_name(&name)) {
                    let _ = std::fs::remove_file(p);
                }
            };
        }
        // macOS delivers "open this file" as an event, at launch or while running. Keep the path for
        // cli_file and tell the page; it asks cli_file, so the file is opened once even if both happen.
        #[cfg(target_os = "macos")]
        if let tauri::RunEvent::Opened { urls } = _event {
            use tauri::Emitter;
            let file = urls
                .into_iter()
                .filter_map(|u| u.to_file_path().ok())
                .map(|p| p.to_string_lossy().into_owned())
                .find(|p| is_sheet(p));
            if let Some(f) = file {
                if let Ok(mut g) = _handle.state::<PendingOpen>().file.lock() {
                    *g = Some(f);
                }
                let _ = _handle.emit("open-file", ());
            }
        }
    });
}
