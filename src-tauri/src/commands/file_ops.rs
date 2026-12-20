use std::fs::{self, File};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};

use chrono::{DateTime, Utc};
use serde::{Deserialize, Serialize};
use tauri::ipc::Response;
use tauri::{AppHandle, Manager};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FileMetadata {
    pub exists: bool,
    pub path: String,
    pub name: String,
    pub extension: String,
    pub size_bytes: u64,
    pub modified_at: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SaveFileResult {
    pub path: String,
    pub backup_path: Option<String>,
    pub bytes_written: u64,
    pub saved_at: String,
}

fn system_time_to_iso(time: SystemTime) -> Option<String> {
    time.duration_since(UNIX_EPOCH).ok()?;
    let dt: DateTime<Utc> = time.into();
    Some(dt.to_rfc3339())
}

fn build_backup_path(target: &Path) -> PathBuf {
    let mut os_name = target.as_os_str().to_os_string();
    os_name.push(".bak");
    PathBuf::from(os_name)
}

fn build_temp_path(target: &Path) -> PathBuf {
    let mut os_name = target.as_os_str().to_os_string();
    os_name.push(".vnoffice.tmp");
    PathBuf::from(os_name)
}

pub fn write_bytes_safely(
    path: &Path,
    data: &[u8],
    create_backup: bool,
) -> Result<SaveFileResult, String> {
    if path.as_os_str().is_empty() {
        return Err("Đường dẫn tệp không được để trống.".to_string());
    }

    if let Some(parent) = path.parent() {
        if !parent.as_os_str().is_empty() && !parent.exists() {
            fs::create_dir_all(parent)
                .map_err(|e| format!("Không thể tạo thư mục lưu trữ: {}", e))?;
        }
    }

    let backup_path = if create_backup && path.exists() {
        let bak = build_backup_path(path);
        fs::copy(path, &bak)
            .map_err(|e| format!("Không thể tạo bản sao lưu (.bak) trước khi ghi đè: {}", e))?;
        Some(bak.to_string_lossy().to_string())
    } else {
        None
    };

    let tmp_path = build_temp_path(path);
    let write_result = (|| -> Result<(), String> {
        let mut tmp_file = File::create(&tmp_path)
            .map_err(|e| format!("Không thể tạo tệp tạm để ghi an toàn: {}", e))?;
        tmp_file
            .write_all(data)
            .map_err(|e| format!("Lỗi khi ghi dữ liệu vào tệp tạm: {}", e))?;
        tmp_file
            .sync_all()
            .map_err(|e| format!("Lỗi đồng bộ dữ liệu xuống ổ đĩa: {}", e))?;
        Ok(())
    })();

    if let Err(err) = write_result {
        let _ = fs::remove_file(&tmp_path);
        return Err(err);
    }

    // On Windows, fs::rename fails if target exists in some cases on older std versions,
    // though std uses MOVEFILE_REPLACE_EXISTING on modern Windows. We handle replacement explicitly as fallback.
    if let Err(rename_err) = fs::rename(&tmp_path, path) {
        if path.exists() {
            if let Err(remove_err) = fs::remove_file(path) {
                let _ = fs::remove_file(&tmp_path);
                return Err(format!(
                    "Không thể thay thế tệp đích (tệp có thể đang mở bởi ứng dụng khác): {} / {}",
                    rename_err, remove_err
                ));
            }
            if let Err(retry_err) = fs::rename(&tmp_path, path) {
                let _ = fs::remove_file(&tmp_path);
                return Err(format!("Không thể hoàn tất lưu tệp: {}", retry_err));
            }
        } else {
            let _ = fs::remove_file(&tmp_path);
            return Err(format!("Không thể hoàn tất lưu tệp: {}", rename_err));
        }
    }

    Ok(SaveFileResult {
        path: path.to_string_lossy().to_string(),
        backup_path,
        bytes_written: data.len() as u64,
        saved_at: Utc::now().to_rfc3339(),
    })
}

pub fn inspect_file_metadata(path: &Path) -> FileMetadata {
    let path_str = path.to_string_lossy().to_string();
    let name = path
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();
    let extension = path
        .extension()
        .map(|e| e.to_string_lossy().to_lowercase())
        .unwrap_or_default();

    match fs::metadata(path) {
        Ok(meta) if meta.is_file() => FileMetadata {
            exists: true,
            path: path_str,
            name,
            extension,
            size_bytes: meta.len(),
            modified_at: meta.modified().ok().and_then(system_time_to_iso),
        },
        _ => FileMetadata {
            exists: false,
            path: path_str,
            name,
            extension,
            size_bytes: 0,
            modified_at: None,
        },
    }
}

fn sanitize_draft_id(draft_id: &str) -> Result<String, String> {
    let cleaned: String = draft_id
        .chars()
        .filter(|c| c.is_ascii_alphanumeric() || *c == '-' || *c == '_')
        .collect();
    if cleaned.is_empty() {
        return Err("Mã bản nháp tự động lưu không hợp lệ.".to_string());
    }
    Ok(cleaned)
}

fn drafts_dir(app: &AppHandle) -> Result<PathBuf, String> {
    let base = app
        .path()
        .app_data_dir()
        .map_err(|e| format!("Không thể xác định thư mục dữ liệu ứng dụng: {}", e))?;
    let dir = base.join("autosave_drafts");
    if !dir.exists() {
        fs::create_dir_all(&dir)
            .map_err(|e| format!("Không thể tạo thư mục bản nháp tự động lưu: {}", e))?;
    }
    Ok(dir)
}

#[tauri::command]
pub fn check_file_exists(path: String) -> FileMetadata {
    inspect_file_metadata(Path::new(&path))
}

#[tauri::command]
pub fn read_file_bytes(path: String) -> Result<Response, String> {
    let p = Path::new(&path);
    if !p.exists() || !p.is_file() {
        return Err("Tệp không tồn tại hoặc đã bị di chuyển.".to_string());
    }
    let bytes = fs::read(p).map_err(|e| format!("Không thể đọc tệp từ ổ đĩa: {}", e))?;
    Ok(Response::new(bytes))
}

#[tauri::command]
pub fn write_file_safe(
    path: String,
    data: Vec<u8>,
    create_backup: bool,
) -> Result<SaveFileResult, String> {
    write_bytes_safely(Path::new(&path), &data, create_backup)
}

#[tauri::command]
pub fn save_autosave_draft(
    app: AppHandle,
    draft_id: String,
    content: String,
) -> Result<String, String> {
    let id = sanitize_draft_id(&draft_id)?;
    let path = drafts_dir(&app)?.join(format!("{}.draft.json", id));
    write_bytes_safely(&path, content.as_bytes(), false)?;
    Ok(path.to_string_lossy().to_string())
}

#[tauri::command]
pub fn load_autosave_draft(app: AppHandle, draft_id: String) -> Result<Option<String>, String> {
    let id = sanitize_draft_id(&draft_id)?;
    let path = drafts_dir(&app)?.join(format!("{}.draft.json", id));
    if !path.exists() {
        return Ok(None);
    }
    let content = fs::read_to_string(&path)
        .map_err(|e| format!("Không thể đọc bản nháp tự động lưu: {}", e))?;
    Ok(Some(content))
}

#[tauri::command]
pub fn clear_autosave_draft(app: AppHandle, draft_id: String) -> Result<(), String> {
    let id = sanitize_draft_id(&draft_id)?;
    let path = drafts_dir(&app)?.join(format!("{}.draft.json", id));
    if path.exists() {
        fs::remove_file(&path)
            .map_err(|e| format!("Không thể xóa bản nháp tự động lưu: {}", e))?;
    }
    Ok(())
}

#[tauri::command]
pub fn get_default_documents_dir(app: AppHandle) -> Result<String, String> {
    match app.path().document_dir() {
        Ok(dir) => Ok(dir.to_string_lossy().to_string()),
        Err(_) => app
            .path()
            .app_data_dir()
            .map(|d| d.to_string_lossy().to_string())
            .map_err(|e| format!("Không thể lấy thư mục tài liệu mặc định: {}", e)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn unique_temp_dir(label: &str) -> PathBuf {
        let nanos = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_nanos())
            .unwrap_or(0);
        let dir = std::env::temp_dir().join(format!(
            "vn_office_test_{}_{}_{}",
            label,
            std::process::id(),
            nanos
        ));
        let _ = fs::create_dir_all(&dir);
        dir
    }

    #[test]
    fn write_new_file_creates_no_backup() {
        let dir = unique_temp_dir("new_file");
        let target = dir.join("sample.docx");
        let res = write_bytes_safely(&target, b"hello vn-office", true).expect("write should succeed");

        assert_eq!(res.bytes_written, 15);
        assert!(res.backup_path.is_none());
        assert_eq!(fs::read(&target).expect("read back"), b"hello vn-office");
        assert!(!build_temp_path(&target).exists());

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn overwrite_with_backup_creates_bak_file() {
        let dir = unique_temp_dir("overwrite_bak");
        let target = dir.join("report.docx");
        write_bytes_safely(&target, b"version-1", true).expect("first write");

        let res = write_bytes_safely(&target, b"version-2-updated", true).expect("second write");
        assert!(res.backup_path.is_some());

        let bak_path = PathBuf::from(res.backup_path.expect("backup path"));
        assert!(bak_path.exists());
        assert_eq!(fs::read(&bak_path).expect("read bak"), b"version-1");
        assert_eq!(fs::read(&target).expect("read target"), b"version-2-updated");
        assert!(!build_temp_path(&target).exists());

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn overwrite_without_backup_skips_bak_file() {
        let dir = unique_temp_dir("overwrite_nobak");
        let target = dir.join("sheet.xlsx");
        write_bytes_safely(&target, b"old", false).expect("first write");

        let res = write_bytes_safely(&target, b"new", false).expect("second write");
        assert!(res.backup_path.is_none());
        assert!(!build_backup_path(&target).exists());
        assert_eq!(fs::read(&target).expect("read target"), b"new");

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn missing_file_metadata_reports_not_exists() {
        let dir = unique_temp_dir("missing_meta");
        let missing = dir.join("does_not_exist.pdf");
        let meta = inspect_file_metadata(&missing);

        assert!(!meta.exists);
        assert_eq!(meta.name, "does_not_exist.pdf");
        assert_eq!(meta.extension, "pdf");
        assert_eq!(meta.size_bytes, 0);
        assert!(meta.modified_at.is_none());

        let _ = fs::remove_dir_all(&dir);
    }
}
