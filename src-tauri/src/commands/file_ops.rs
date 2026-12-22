use std::fs::{self, File};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};

use super::trusted_paths::TrustedPaths;
use chrono::{DateTime, Utc};
use serde::{Deserialize, Serialize};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;
use tauri::http::HeaderMap;
use tauri::ipc::{InvokeBody, Request, Response};
use tauri::{AppHandle, Manager, State};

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
    static NEXT: AtomicU64 = AtomicU64::new(0);
    let n = NEXT.fetch_add(1, Ordering::Relaxed);
    target.with_file_name(format!(".{}-{n}.vnoffice.tmp", std::process::id()))
}

// MoveFileEx can fail briefly while a scanner or another app holds the file.
// Never unlink the original. Only remove the staging file owned by this call.
fn replace_file(staging: &Path, destination: &Path) -> std::io::Result<()> {
    let mut retries = 4;
    loop {
        match fs::rename(staging, destination) {
            Err(e)
                if cfg!(windows)
                    && retries > 0
                    && matches!(e.raw_os_error(), Some(5 | 32 | 33)) =>
            {
                retries -= 1;
                std::thread::sleep(Duration::from_millis(200));
            }
            result => return result,
        }
    }
}

// Scan only direct children of our own drafts folder. Never follow a junction.
pub fn cleanup_draft_temps(app_data: &Path) {
    let dir = app_data.join("autosave_drafts");
    let Ok(meta) = dir.symlink_metadata() else {
        return;
    };
    if !meta.is_dir() || meta.is_symlink() {
        return;
    }
    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        const FILE_ATTRIBUTE_REPARSE_POINT: u32 = 0x400;
        if meta.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
            return;
        }
    }
    let Ok(entries) = fs::read_dir(dir) else {
        return;
    };
    for entry in entries.flatten() {
        if entry
            .file_name()
            .to_string_lossy()
            .ends_with(".vnoffice.tmp")
            && entry.file_type().is_ok_and(|kind| kind.is_file())
        {
            let _ = fs::remove_file(entry.path());
        }
    }
}

// Never copy directly through a pre-existing .bak: it could be a hard link
// to a file the user did not select. Replace the directory entry instead.
fn create_backup_file(path: &Path, backup: &Path) -> std::io::Result<()> {
    let mut source = File::open(path)?;
    let staging = build_temp_path(backup);
    let mut output = File::create_new(&staging)?;
    let result = std::io::copy(&mut source, &mut output);
    drop(output);
    result
        .and_then(|_| replace_file(&staging, backup))
        .inspect_err(|_| {
            let _ = fs::remove_file(&staging);
        })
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
        if fs::symlink_metadata(&bak).is_ok_and(|meta| !meta.is_file() || meta.is_symlink()) {
            return Err("Đường dẫn bản sao lưu không hợp lệ.".into());
        }
        create_backup_file(path, &bak)
            .map_err(|e| format!("Không thể tạo bản sao lưu (.bak) trước khi ghi đè: {}", e))?;
        Some(bak.to_string_lossy().to_string())
    } else {
        None
    };

    let tmp_path = build_temp_path(path);
    // Never follow a pre-existing link or remove a temp file we did not create.
    let tmp_file = File::create_new(&tmp_path)
        .map_err(|e| format!("Không thể tạo tệp tạm để ghi an toàn: {e}"))?;
    let write_result = (move || -> Result<(), String> {
        let mut tmp_file = tmp_file;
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

    if let Err(e) = replace_file(&tmp_path, path) {
        let _ = fs::remove_file(&tmp_path);
        return Err(format!("Không thể thay thế tệp. Hãy đóng tệp trong ứng dụng khác rồi thử lại. Bản gốc vẫn được giữ nguyên. ({e})"));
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
pub fn check_file_exists(
    path: String,
    trusted: State<'_, TrustedPaths>,
) -> Result<FileMetadata, String> {
    trusted.read(Path::new(&path))?;
    Ok(inspect_file_metadata(Path::new(&path)))
}

fn read_selected(trusted: &TrustedPaths, path: &Path) -> Result<Vec<u8>, String> {
    fs::read(trusted.read(path)?).map_err(|e| format!("Không thể đọc tệp từ ổ đĩa: {e}"))
}

#[tauri::command]
pub fn read_file_bytes(path: String, trusted: State<'_, TrustedPaths>) -> Result<Response, String> {
    read_selected(&trusted, Path::new(&path)).map(Response::new)
}

fn write_selected(
    trusted: &TrustedPaths,
    path: &Path,
    data: &[u8],
    backup: bool,
) -> Result<SaveFileResult, String> {
    let mut result = write_bytes_safely(&trusted.write(path)?, data, backup)?;
    // Keep the original display/lookup path even on Windows (canonical paths use a verbatim prefix).
    result.path = path.to_string_lossy().into_owned();
    if result.backup_path.is_some() {
        result.backup_path = Some(build_backup_path(path).to_string_lossy().into_owned());
    }
    Ok(result)
}

fn write_request(
    trusted: &TrustedPaths,
    headers: &HeaderMap,
    body: &InvokeBody,
) -> Result<SaveFileResult, String> {
    let InvokeBody::Raw(bytes) = body else {
        return Err("Dữ liệu lưu tệp phải ở dạng nhị phân.".into());
    };
    let encoded = headers
        .get("x-path")
        .and_then(|h| h.to_str().ok())
        .ok_or("Thiếu đường dẫn lưu tệp.")?;
    let path = percent_encoding::percent_decode_str(encoded)
        .decode_utf8()
        .map_err(|_| "Đường dẫn lưu tệp không đúng mã UTF-8.")?;
    let backup = match headers.get("x-backup").and_then(|h| h.to_str().ok()) {
        Some("1") => true,
        Some("0") => false,
        _ => return Err("Tùy chọn sao lưu không hợp lệ.".into()),
    };
    write_selected(trusted, Path::new(path.as_ref()), bytes, backup)
}

#[tauri::command(async)]
pub fn write_file_safe(
    request: Request<'_>,
    trusted: State<'_, TrustedPaths>,
) -> Result<SaveFileResult, String> {
    write_request(&trusted, request.headers(), request.body())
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
        fs::remove_file(&path).map_err(|e| format!("Không thể xóa bản nháp tự động lưu: {}", e))?;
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

    fn assert_no_temps(dir: &Path) {
        assert!(!fs::read_dir(dir).unwrap().any(|entry| entry
            .unwrap()
            .file_name()
            .to_string_lossy()
            .ends_with(".vnoffice.tmp")));
    }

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
        let res =
            write_bytes_safely(&target, b"hello vn-office", true).expect("write should succeed");

        assert_eq!(res.bytes_written, 15);
        assert!(res.backup_path.is_none());
        assert_eq!(fs::read(&target).expect("read back"), b"hello vn-office");
        assert_no_temps(&dir);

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
        assert_eq!(
            fs::read(&target).expect("read target"),
            b"version-2-updated"
        );
        assert_no_temps(&dir);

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

    fn test_db() -> rusqlite::Connection {
        let db = rusqlite::Connection::open_in_memory().unwrap();
        crate::commands::db_ops::init_db(&db).unwrap();
        db
    }

    #[test]
    fn recent_row_alone_never_authorizes_read_or_overwrite() {
        let dir = unique_temp_dir("recent");
        let file = dir.join("test.docx");
        fs::write(&file, b"original").unwrap();
        let db = test_db();
        db.execute(
            "INSERT INTO recent_files (path,name,file_type,last_opened_at)
            VALUES (?1,'test.docx','docx','2026')",
            [file.to_str().unwrap()],
        )
        .unwrap();
        let trust = TrustedPaths::load(&db).unwrap();
        assert_eq!(
            read_selected(&trust, &file).unwrap_err(),
            super::super::trusted_paths::NOT_SELECTED
        );
        assert!(write_selected(&trust, &file, b"new", true).is_err());
        assert_eq!(fs::read(&file).unwrap(), b"original");
        assert!(!build_backup_path(&file).exists());
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn selected_save_as_can_be_reopened_after_restart_but_backup_is_private() {
        let dir = unique_temp_dir("save_as");
        let file = dir.join("Báo cáo.DOCX");
        let db = test_db();
        let trust = TrustedPaths::default();
        trust.selected(&db, &file, true).unwrap();
        let result = write_selected(&trust, &file, b"first", true).unwrap();
        assert_eq!(Path::new(&result.path), file);
        let reloaded = TrustedPaths::load(&db).unwrap();
        assert_eq!(read_selected(&reloaded, &file).unwrap(), b"first");
        write_selected(&reloaded, &file, b"second", true).unwrap();
        let backup = build_backup_path(&file);
        assert_eq!(fs::read(&backup).unwrap(), b"first");
        assert!(read_selected(&reloaded, &backup).is_err());
        assert!(write_selected(&reloaded, &backup, b"bad", false).is_err());
        assert!(reloaded.write(&dir.join("other.docx")).is_err());
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn selection_rejects_unsafe_extensions_and_traversal() {
        let dir = unique_temp_dir("formats");
        let db = test_db();
        let trust = TrustedPaths::default();
        for ext in [
            "exe",
            "DLL",
            "bak",
            "zip",
            "png",
            "docx.exe",
            "exe:stream.pdf",
        ] {
            assert!(trust
                .selected(&db, &dir.join(format!("file.{ext}")), true)
                .is_err());
        }
        for ext in ["docx", "xlsx", "xls", "ods", "pdf", "csv", "tsv"] {
            trust
                .selected(&db, &dir.join(format!("file.{ext}")), true)
                .unwrap();
        }
        let traversal = dir.join("inner").join("..").join("file.docx");
        assert!(trust.selected(&db, &traversal, true).is_err());
        assert!(trust.write(&traversal).is_err());
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn redirecting_selected_parent_cannot_escape_even_after_reload() {
        let dir = unique_temp_dir("redirect");
        let parent = dir.join("selected");
        let outside = dir.join("outside");
        fs::create_dir(&parent).unwrap();
        fs::create_dir(&outside).unwrap();
        let path = parent.join("book.xlsx");
        let db = test_db();
        TrustedPaths::default().selected(&db, &path, true).unwrap();
        fs::remove_dir(&parent).unwrap();
        fs::write(outside.join("book.xlsx"), b"original").unwrap();
        #[cfg(unix)]
        std::os::unix::fs::symlink(&outside, &parent).unwrap();
        #[cfg(windows)]
        if std::os::windows::fs::symlink_dir(&outside, &parent).is_err() {
            // Windows without Developer Mode allows directory junctions instead.
            let status = std::process::Command::new("powershell.exe")
                .args(["-NoProfile", "-NonInteractive", "-Command",
                    "New-Item -ItemType Junction -Path $env:VN_LINK -Target $env:VN_TARGET -ErrorAction Stop | Out-Null"])
                .env("VN_LINK", &parent).env("VN_TARGET", &outside).status().unwrap();
            assert!(status.success());
        }
        assert_eq!(fs::read(&path).unwrap(), b"original");
        let trust = TrustedPaths::load(&db).unwrap();
        assert!(read_selected(&trust, &path).is_err());
        assert!(write_selected(&trust, &path, b"bad", false).is_err());
        assert_eq!(fs::read(outside.join("book.xlsx")).unwrap(), b"original");
        #[cfg(windows)]
        fs::remove_dir(&parent).unwrap();
        #[cfg(unix)]
        fs::remove_file(&parent).unwrap();
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn cannot_follow_preexisting_temporary_file() {
        let dir = unique_temp_dir("temp_link");
        let file = dir.join("target.docx");
        let other = dir.join("other.txt");
        fs::write(&other, b"original").unwrap();
        let occupied = build_temp_path(&file);
        fs::hard_link(&other, &occupied).unwrap();
        write_bytes_safely(&file, b"changed", false).unwrap();
        assert_eq!(fs::read(&occupied).unwrap(), b"original");
        assert_eq!(fs::read(other).unwrap(), b"original");
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn replacing_backup_does_not_write_through_a_hard_link() {
        let dir = unique_temp_dir("backup_link");
        let file = dir.join("selected.docx");
        let outside = dir.join("other.txt");
        let backup = build_backup_path(&file);
        fs::write(&file, b"previous").unwrap();
        fs::write(&outside, b"private").unwrap();
        fs::hard_link(&outside, &backup).unwrap();
        write_bytes_safely(&file, b"new", true).unwrap();
        assert_eq!(fs::read(&outside).unwrap(), b"private");
        assert_eq!(fs::read(backup).unwrap(), b"previous");
        fs::remove_dir_all(dir).unwrap();
    }

    fn write_headers(path: &Path, backup: bool) -> HeaderMap {
        let mut headers = HeaderMap::new();
        let encoded = percent_encoding::utf8_percent_encode(
            path.to_str().unwrap(),
            percent_encoding::NON_ALPHANUMERIC,
        )
        .to_string();
        headers.insert("x-path", encoded.parse().unwrap());
        headers.insert("x-backup", if backup { "1" } else { "0" }.parse().unwrap());
        headers
    }

    #[test]
    fn raw_write_checks_grant_and_decodes_vietnamese_path_once() {
        let dir = unique_temp_dir("raw");
        let file = dir.join("Hồ sơ 50% + #1 %20.docx");
        let trust = TrustedPaths::default();
        let headers = write_headers(&file, true);
        let raw = InvokeBody::Raw(vec![0, 255, 128]);
        assert_eq!(
            write_request(&trust, &headers, &raw).unwrap_err(),
            super::super::trusted_paths::NOT_SELECTED
        );
        assert!(!file.exists());
        trust.selected(&test_db(), &file, true).unwrap();
        assert!(write_request(&trust, &headers, &InvokeBody::Json(serde_json::json!({}))).is_err());
        assert!(write_request(&trust, &HeaderMap::new(), &raw).is_err());
        let mut malformed = headers.clone();
        malformed.insert("x-path", "%FF".parse().unwrap());
        assert!(write_request(&trust, &malformed, &raw).is_err());
        assert!(!file.exists());
        write_request(&trust, &headers, &raw).unwrap();
        write_request(&trust, &headers, &InvokeBody::Raw(vec![42])).unwrap();
        assert_eq!(fs::read(build_backup_path(&file)).unwrap(), [0, 255, 128]);
        assert_eq!(fs::read(&file).unwrap(), [42]);
        assert_no_temps(&dir);
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn cleanup_only_removes_temporary_files_inside_drafts() {
        let root = unique_temp_dir("cleanup");
        let drafts = root.join("autosave_drafts");
        let child = drafts.join("subdir");
        fs::create_dir_all(&child).unwrap();
        let orphan = drafts.join("old.draft.json.vnoffice.tmp");
        let keep = [
            root.join("other.vnoffice.tmp"),
            child.join("nested.vnoffice.tmp"),
            drafts.join("saved.draft.json"),
            drafts.join("x.tmp"),
        ];
        for path in keep.iter().chain([&orphan]) {
            fs::write(path, b"data").unwrap();
        }
        cleanup_draft_temps(&root);
        assert!(!orphan.exists());
        assert!(keep.iter().all(|p| p.exists()));
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn overlapping_saves_use_separate_staging_files_and_publish_whole_contents() {
        let dir = unique_temp_dir("overlap");
        let target = dir.join("same.xlsx");
        assert_ne!(build_temp_path(&target), build_temp_path(&target));
        let barrier = std::sync::Barrier::new(2);
        let save = |byte| {
            let data = vec![byte; 256 * 1024];
            barrier.wait();
            write_bytes_safely(&target, &data, false).unwrap();
        };
        std::thread::scope(|scope| {
            scope.spawn(|| save(1));
            save(2);
        });
        let bytes = fs::read(&target).unwrap();
        assert!(bytes == vec![1; 256 * 1024] || bytes == vec![2; 256 * 1024]);
        assert_no_temps(&dir);
        fs::remove_dir_all(dir).unwrap();
    }

    #[cfg(windows)]
    #[test]
    fn locked_destination_keeps_original_and_retries() {
        use std::os::windows::fs::OpenOptionsExt;
        let dir = unique_temp_dir("locked");
        let target = dir.join("report.pdf");
        fs::write(&target, b"original").unwrap();
        // Permit reads, deny sharing for delete/rename.
        let locked = File::options()
            .read(true)
            .share_mode(1)
            .open(&target)
            .unwrap();
        let start = std::time::Instant::now();
        let error = write_bytes_safely(&target, b"replacement", false).unwrap_err();
        assert!(error.contains("Bản gốc"));
        assert!(start.elapsed() >= Duration::from_millis(700));
        assert_eq!(fs::read(&target).unwrap(), b"original");
        assert_no_temps(&dir);
        drop(locked);
        write_bytes_safely(&target, b"after unlock", false).unwrap();
        assert_eq!(fs::read(&target).unwrap(), b"after unlock");
        fs::remove_dir_all(dir).unwrap();
    }

    #[cfg(windows)]
    fn peak_working_set() -> usize {
        use windows_sys::Win32::System::{
            ProcessStatus::{K32GetProcessMemoryInfo, PROCESS_MEMORY_COUNTERS},
            Threading::GetCurrentProcess,
        };
        let mut info = PROCESS_MEMORY_COUNTERS::default();
        let size = std::mem::size_of_val(&info) as u32;
        // SAFETY: The current process pseudo-handle is valid; the struct is
        // writable for the exact size passed to the Win32 function.
        let ok = unsafe { K32GetProcessMemoryInfo(GetCurrentProcess(), &mut info, size) };
        assert_ne!(ok, 0);
        info.PeakWorkingSetSize
    }

    #[test]
    fn raw_write_50_mib_does_not_duplicate_payload() {
        const MIB: usize = 1024 * 1024;
        let dir = unique_temp_dir("large");
        let file = dir.join("Dữ liệu lớn.pdf");
        let trust = TrustedPaths::default();
        trust.selected(&test_db(), &file, true).unwrap();
        let headers = write_headers(&file, false);
        let body = InvokeBody::Raw(vec![0x5a; 50 * MIB]);
        #[cfg(windows)]
        let before = peak_working_set();
        let result = write_request(&trust, &headers, &body).unwrap();
        #[cfg(windows)]
        {
            let extra = peak_working_set().saturating_sub(before);
            println!("Peak working set increase after receiving 50 MiB: {extra} bytes");
            assert!(extra < 24 * MIB, "unexpected memory increase: {extra}");
        }
        assert_eq!(result.bytes_written, (50 * MIB) as u64);
        assert_eq!(fs::metadata(&file).unwrap().len(), result.bytes_written);
        assert_no_temps(&dir);
        fs::remove_dir_all(dir).unwrap();
    }
}
