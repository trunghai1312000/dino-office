use rusqlite::Connection;
use std::collections::HashMap;
use std::fs;
use std::path::{Component, Path, PathBuf};
use std::sync::Mutex;

pub const NOT_SELECTED: &str = "Tệp này chưa được bạn chọn trong ứng dụng.";
const INVALID: &str = "Đường dẫn tệp không hợp lệ hoặc đã bị chuyển hướng.";
const STORAGE: &str = "Không thể truy cập danh sách tệp đã chọn.";

// Keep the spelling returned to the UI separately from the resolved destination.
// Never re-resolve a saved grant at startup: a junction may have changed.
#[derive(Default)]
pub struct TrustedPaths(Mutex<HashMap<PathBuf, PathBuf>>);

fn extension(path: &Path) -> String {
    path.extension()
        .and_then(|s| s.to_str())
        .unwrap_or("")
        .to_ascii_lowercase()
}

fn validate_name(path: &Path) -> Result<(), String> {
    if !path.is_absolute()
        || path.file_name().is_none()
        || path.components().any(|c| match c {
            Component::ParentDir => true,
            Component::Normal(s) => s.to_string_lossy().contains(':'),
            #[cfg(windows)]
            Component::Prefix(p) => !matches!(
                p.kind(),
                std::path::Prefix::Disk(_)
                    | std::path::Prefix::VerbatimDisk(_)
                    | std::path::Prefix::UNC(..)
                    | std::path::Prefix::VerbatimUNC(..)
            ),
            _ => false,
        })
    {
        return Err(INVALID.into());
    }
    if !matches!(
        extension(path).as_str(),
        "docx" | "xlsx" | "xls" | "ods" | "pdf" | "csv" | "tsv"
    ) {
        return Err("Định dạng tệp không được phép.".into());
    }
    Ok(())
}

fn protected_directory(parent: &Path) -> bool {
    if parent.parent().is_none() {
        return true;
    }
    #[cfg(windows)]
    {
        let normalized = |p: &Path| {
            p.to_string_lossy()
                .trim_start_matches(r"\\?\")
                .to_lowercase()
        };
        let dir = PathBuf::from(normalized(parent));
        let defaults = [
            r"C:\Windows",
            r"C:\Program Files",
            r"C:\Program Files (x86)",
            r"C:\ProgramData",
        ];
        let vars = [
            "SystemRoot",
            "ProgramFiles",
            "ProgramFiles(x86)",
            "ProgramW6432",
            "ProgramData",
        ];
        for root in defaults
            .iter()
            .map(PathBuf::from)
            .chain(vars.iter().filter_map(std::env::var_os).map(PathBuf::from))
        {
            if dir.starts_with(normalized(&root)) {
                return true;
            }
        }
    }
    false
}

fn resolve(path: &Path, writing: bool) -> Result<PathBuf, String> {
    let parent = path
        .parent()
        .ok_or(INVALID)?
        .canonicalize()
        .map_err(|_| INVALID)?;
    if writing && protected_directory(&parent) {
        return Err("Không được lưu tệp vào thư mục hệ thống hoặc thư mục gốc ổ đĩa.".into());
    }
    let target = parent.join(path.file_name().ok_or(INVALID)?);
    match fs::symlink_metadata(&target) {
        Ok(meta) if meta.is_file() && !meta.is_symlink() => {
            let real = target.canonicalize().map_err(|_| INVALID)?;
            if real != target {
                return Err(INVALID.into());
            }
        }
        Err(e) if e.kind() == std::io::ErrorKind::NotFound && writing => (),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => {
            return Err("Tệp không tồn tại hoặc đã bị di chuyển.".into())
        }
        _ => return Err(INVALID.into()),
    }
    Ok(target)
}

impl TrustedPaths {
    pub fn load(conn: &Connection) -> rusqlite::Result<Self> {
        let mut stmt = conn.prepare("SELECT path, canonical_path FROM trusted_paths")?;
        let rows = stmt.query_map([], |row| {
            Ok((
                PathBuf::from(row.get::<_, String>(0)?),
                PathBuf::from(row.get::<_, String>(1)?),
            ))
        })?;
        Ok(Self(Mutex::new(rows.collect::<rusqlite::Result<_>>()?)))
    }

    // Rust-only. No IPC command accepts a path to register.
    pub fn selected(&self, conn: &Connection, path: &Path, saving: bool) -> Result<String, String> {
        validate_name(path)?;
        let canonical = resolve(path, saving)?;
        let name = path.to_str().ok_or(INVALID)?;
        let mut grants = self.0.lock().map_err(|_| STORAGE)?;
        conn.execute(
            "INSERT OR REPLACE INTO trusted_paths(path, canonical_path) VALUES (?1, ?2)",
            [name, canonical.to_str().ok_or(INVALID)?],
        )
        .map_err(|_| STORAGE)?;
        grants.insert(path.to_owned(), canonical);
        Ok(name.to_owned())
    }

    fn checked(&self, path: &Path, writing: bool) -> Result<PathBuf, String> {
        validate_name(path)?;
        let granted = self
            .0
            .lock()
            .map_err(|_| STORAGE)?
            .get(path)
            .cloned()
            .ok_or(NOT_SELECTED)?;
        if resolve(path, writing)? != granted {
            return Err(INVALID.into());
        }
        Ok(granted)
    }

    pub fn read(&self, path: &Path) -> Result<PathBuf, String> {
        self.checked(path, false)
    }

    pub fn write(&self, path: &Path) -> Result<PathBuf, String> {
        self.checked(path, true)
    }
}

#[cfg(all(test, windows))]
mod tests {
    use super::*;

    #[test]
    fn block_system_directories_and_drive_roots_only_on_component_boundaries() {
        for dir in [
            r"C:\",
            r"D:\",
            r"\\?\C:\WINDOWS\Temp",
            r"C:\program files\App",
            r"C:\Program Files (x86)",
            r"C:\ProgramData\App",
        ] {
            assert!(protected_directory(Path::new(dir)), "{dir}");
        }
        assert!(!protected_directory(Path::new(r"C:\WindowsDocs")));
        assert!(!protected_directory(Path::new(r"C:\Users\Office")));
    }
}
