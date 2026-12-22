use super::db_ops::DbState;
use super::trusted_paths::TrustedPaths;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use tauri::{AppHandle, Manager, State};
use tauri_plugin_dialog::{DialogExt, FilePath};

#[derive(Default)]
pub struct PendingFiles(Mutex<Vec<String>>);

fn register(app: &AppHandle, path: &Path, saving: bool) -> Result<String, String> {
    let db = app.state::<DbState>();
    let conn =
        db.0.lock()
            .map_err(|_| "Không thể truy cập cơ sở dữ liệu cục bộ.")?;
    app.state::<TrustedPaths>().selected(&conn, path, saving)
}

fn local(file: FilePath) -> Result<PathBuf, String> {
    file.into_path()
        .map_err(|_| "Vui lòng chọn tệp trên máy tính.".into())
}

// Only native argv and WindowEvent::DragDrop call this. The webview can drain
// the queue, but cannot add entries by synthesizing an event.
pub fn enqueue(app: &AppHandle, paths: impl IntoIterator<Item = PathBuf>) {
    let pending = app.state::<PendingFiles>();
    for path in paths {
        let ext = path
            .extension()
            .and_then(|e| e.to_str())
            .unwrap_or("")
            .to_ascii_lowercase();
        if !matches!(ext.as_str(), "docx" | "xlsx" | "xls" | "ods" | "pdf") {
            continue;
        }
        if let Ok(name) = register(app, &path, false) {
            if let Ok(mut queue) = pending.0.lock() {
                queue.push(name);
            }
        }
    }
}

#[tauri::command]
pub fn take_pending_files(pending: State<'_, PendingFiles>) -> Result<Vec<String>, String> {
    let mut queue = pending
        .0
        .lock()
        .map_err(|_| "Không thể lấy danh sách tệp chờ mở.")?;
    Ok(std::mem::take(&mut *queue))
}

#[tauri::command]
pub async fn select_document(app: AppHandle) -> Result<Option<String>, String> {
    let picked = app
        .dialog()
        .file()
        .set_title("Chọn tài liệu mở bằng VN-Office")
        .add_filter("Tài liệu văn phòng", &["docx", "xlsx", "xls", "ods", "pdf"])
        .add_filter("Văn bản Word", &["docx"])
        .add_filter("Bảng tính Excel / ODS", &["xlsx", "xls", "ods"])
        .add_filter("Tài liệu PDF", &["pdf"])
        .blocking_pick_file();
    picked
        .map(|file| register(&app, &local(file)?, false))
        .transpose()
}

#[tauri::command]
pub async fn select_pdfs(app: AppHandle) -> Result<Vec<String>, String> {
    app.dialog()
        .file()
        .set_title("Chọn các tệp PDF cần gộp")
        .add_filter("Tài liệu PDF", &["pdf"])
        .blocking_pick_files()
        .unwrap_or_default()
        .into_iter()
        .map(|file| register(&app, &local(file)?, false))
        .collect()
}

#[tauri::command]
pub async fn select_save_path(
    app: AppHandle,
    default_file_name: String,
    module_type: String,
    default_dir: Option<String>,
) -> Result<Option<String>, String> {
    let label = match module_type.as_str() {
        "docx" => "Văn bản Word",
        "xlsx" => "Bảng tính Excel",
        "pdf" => "Tài liệu PDF",
        _ => return Err("Định dạng lưu không được hỗ trợ.".into()),
    };
    let name = Path::new(&default_file_name)
        .file_name()
        .and_then(|n| n.to_str())
        .ok_or("Tên tệp không hợp lệ.")?;
    let mut dialog = app
        .dialog()
        .file()
        .set_title("Lưu tài liệu")
        .set_file_name(name)
        .add_filter(label, &[module_type.as_str()]);
    if let Some(dir) = default_dir.filter(|d| !d.is_empty()) {
        dialog = dialog.set_directory(dir);
    }
    dialog
        .blocking_save_file()
        .map(|file| register(&app, &local(file)?, true))
        .transpose()
}

// A default directory is only a dialog preference. It never grants file access.
#[tauri::command]
pub async fn select_folder(
    app: AppHandle,
    default_path: Option<String>,
) -> Result<Option<String>, String> {
    let mut dialog = app.dialog().file().set_title("Chọn thư mục lưu mặc định");
    if let Some(dir) = default_path.filter(|d| !d.is_empty()) {
        dialog = dialog.set_directory(dir);
    }
    dialog
        .blocking_pick_folder()
        .map(|file| Ok(local(file)?.to_string_lossy().into_owned()))
        .transpose()
}

#[tauri::command]
pub fn reveal_selected_file(path: String, trusted: State<'_, TrustedPaths>) -> Result<(), String> {
    let target = trusted.read(Path::new(&path))?;
    tauri_plugin_opener::reveal_item_in_dir(target)
        .map_err(|e| format!("Không thể mở thư mục chứa tệp: {e}"))
}
