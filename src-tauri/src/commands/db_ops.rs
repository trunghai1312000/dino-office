use std::path::Path;
use std::sync::Mutex;

use chrono::Utc;
use rusqlite::{params, Connection};
use serde::{Deserialize, Serialize};
use tauri::State;

pub struct DbState(pub Mutex<Connection>);

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RecentFileRecord {
    pub id: i64,
    pub path: String,
    pub name: String,
    pub file_type: String,
    pub size_bytes: u64,
    pub last_opened_at: String,
    pub pinned: bool,
    pub exists: bool,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct UpsertRecentFileInput {
    pub path: String,
    pub name: String,
    pub file_type: String,
    pub size_bytes: u64,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct AppSettings {
    pub default_save_dir: String,
    pub auto_save_enabled: bool,
    pub auto_save_interval_minutes: u32,
    pub create_backup_before_overwrite: bool,
    pub compact_sidebar_by_default: bool,
}

impl Default for AppSettings {
    fn default() -> Self {
        Self {
            default_save_dir: String::new(),
            auto_save_enabled: true,
            auto_save_interval_minutes: 3,
            create_backup_before_overwrite: true,
            compact_sidebar_by_default: false,
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TemplateRecord {
    pub id: String,
    pub title: String,
    pub description: String,
    pub module_type: String,
    pub category: String,
    pub standard_badge: String,
    pub preview_snippet: String,
    pub is_builtin: bool,
}

pub fn init_db(conn: &Connection) -> rusqlite::Result<()> {
    conn.execute_batch(
        "
        PRAGMA journal_mode = WAL;
        PRAGMA foreign_keys = ON;

        CREATE TABLE IF NOT EXISTS recent_files (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            path TEXT NOT NULL UNIQUE,
            name TEXT NOT NULL,
            file_type TEXT NOT NULL CHECK (file_type IN ('docx', 'xlsx', 'pdf')),
            size_bytes INTEGER NOT NULL DEFAULT 0,
            last_opened_at TEXT NOT NULL,
            pinned INTEGER NOT NULL DEFAULT 0
        );

        CREATE INDEX IF NOT EXISTS idx_recent_files_sort
            ON recent_files (pinned DESC, last_opened_at DESC);

        CREATE TABLE IF NOT EXISTS app_settings (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS templates (
            id TEXT PRIMARY KEY,
            title TEXT NOT NULL,
            description TEXT NOT NULL,
            module_type TEXT NOT NULL CHECK (module_type IN ('docx', 'xlsx', 'pdf')),
            category TEXT NOT NULL,
            standard_badge TEXT NOT NULL,
            preview_snippet TEXT NOT NULL,
            is_builtin INTEGER NOT NULL DEFAULT 1
        );
        ",
    )?;

    let template_count: i64 =
        conn.query_row("SELECT COUNT(*) FROM templates", [], |row| row.get(0))?;

    if template_count == 0 {
        let builtins = [
            (
                "nd30-cong-van",
                "Công văn hành chính",
                "Mẫu công văn chuẩn Quốc hiệu, Tiêu ngữ, Số/Ký hiệu, Nơi nhận và khối chữ ký.",
                "docx",
                "Hành chính - NĐ30",
                "Chuẩn NĐ 30/2020/NĐ-CP",
                "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc\nSố: .../CV-...",
            ),
            (
                "nd30-to-trinh",
                "Tờ trình đề xuất",
                "Bố cục chuẩn trình lãnh đạo phê duyệt chủ trương, kế hoạch hoặc kinh phí.",
                "docx",
                "Hành chính - NĐ30",
                "Chuẩn NĐ 30/2020/NĐ-CP",
                "TỜ TRÌNH\nV/v đề xuất ...\nKính gửi: Ban Giám đốc",
            ),
            (
                "nd30-quyet-dinh",
                "Quyết định nội bộ",
                "Mẫu quyết định ban hành quy chế, nhân sự hoặc thành lập tổ công tác.",
                "docx",
                "Hành chính - NĐ30",
                "Chuẩn NĐ 30/2020/NĐ-CP",
                "QUYẾT ĐỊNH\nVề việc ...\nĐiều 1. ...",
            ),
            (
                "nd30-bien-ban-hop",
                "Biên bản cuộc họp",
                "Ghi nhận thành phần tham dự, nội dung thảo luận, kết luận và phân công.",
                "docx",
                "Văn bản nội bộ",
                "Chuẩn nội bộ",
                "BIÊN BẢN HỌP\nThời gian: ...\nThành phần tham dự: ...",
            ),
            (
                "xlsx-du-toan",
                "Bảng dự toán kinh phí",
                "Mẫu bảng tính dự toán hạng mục, đơn giá, số lượng và tổng cộng tự động.",
                "xlsx",
                "Bảng tính",
                "Mẫu Excel nội bộ",
                "STT | Nội dung chi | ĐVT | SL | Đơn giá | Thành tiền",
            ),
        ];

        let mut stmt = conn.prepare(
            "INSERT INTO templates (id, title, description, module_type, category, standard_badge, preview_snippet, is_builtin)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, 1)",
        )?;
        for (id, title, desc, module_type, category, badge, preview) in builtins {
            stmt.execute(params![id, title, desc, module_type, category, badge, preview])?;
        }
    }

    Ok(())
}

fn lock_conn<'a>(state: &'a State<'a, DbState>) -> Result<std::sync::MutexGuard<'a, Connection>, String> {
    state
        .0
        .lock()
        .map_err(|_| "Không thể truy cập cơ sở dữ liệu cục bộ.".to_string())
}

pub fn get_recent_files_impl(conn: &Connection) -> Result<Vec<RecentFileRecord>, String> {
    let mut stmt = conn
        .prepare(
            "SELECT id, path, name, file_type, size_bytes, last_opened_at, pinned
             FROM recent_files
             ORDER BY pinned DESC, last_opened_at DESC
             LIMIT 100",
        )
        .map_err(|e| format!("Lỗi truy vấn danh sách tệp gần đây: {}", e))?;

    let rows = stmt
        .query_map([], |row| {
            let path: String = row.get(1)?;
            let exists = Path::new(&path).is_file();
            Ok(RecentFileRecord {
                id: row.get(0)?,
                path,
                name: row.get(2)?,
                file_type: row.get(3)?,
                size_bytes: row.get::<_, i64>(4)?.max(0) as u64,
                last_opened_at: row.get(5)?,
                pinned: row.get::<_, i64>(6)? != 0,
                exists,
            })
        })
        .map_err(|e| format!("Lỗi đọc danh sách tệp gần đây: {}", e))?;

    let mut items = Vec::new();
    for row in rows {
        items.push(row.map_err(|e| format!("Lỗi đọc bản ghi tệp gần đây: {}", e))?);
    }
    Ok(items)
}

pub fn upsert_recent_file_impl(
    conn: &Connection,
    input: UpsertRecentFileInput,
) -> Result<Vec<RecentFileRecord>, String> {
    let file_type = input.file_type.to_lowercase();
    if !matches!(file_type.as_str(), "docx" | "xlsx" | "pdf") {
        return Err("Định dạng tệp không được hỗ trợ (chỉ chấp nhận docx, xlsx, pdf).".to_string());
    }

    let now = Utc::now().to_rfc3339();
    conn.execute(
        "INSERT INTO recent_files (path, name, file_type, size_bytes, last_opened_at, pinned)
         VALUES (?1, ?2, ?3, ?4, ?5, 0)
         ON CONFLICT(path) DO UPDATE SET
            name = excluded.name,
            file_type = excluded.file_type,
            size_bytes = excluded.size_bytes,
            last_opened_at = excluded.last_opened_at",
        params![
            input.path,
            input.name,
            file_type,
            input.size_bytes as i64,
            now
        ],
    )
    .map_err(|e| format!("Không thể lưu lịch sử mở tệp: {}", e))?;

    get_recent_files_impl(conn)
}

pub fn toggle_pin_recent_file_impl(conn: &Connection, path: &str) -> Result<Vec<RecentFileRecord>, String> {
    conn.execute(
        "UPDATE recent_files SET pinned = CASE WHEN pinned = 1 THEN 0 ELSE 1 END WHERE path = ?1",
        params![path],
    )
    .map_err(|e| format!("Không thể cập nhật trạng thái ghim tệp: {}", e))?;
    get_recent_files_impl(conn)
}

pub fn remove_recent_file_impl(conn: &Connection, path: &str) -> Result<Vec<RecentFileRecord>, String> {
    conn.execute("DELETE FROM recent_files WHERE path = ?1", params![path])
        .map_err(|e| format!("Không thể xóa tệp khỏi lịch sử: {}", e))?;
    get_recent_files_impl(conn)
}

pub fn clear_recent_files_impl(conn: &Connection) -> Result<(), String> {
    conn.execute("DELETE FROM recent_files", [])
        .map_err(|e| format!("Không thể xóa toàn bộ lịch sử: {}", e))?;
    Ok(())
}

pub fn get_settings_impl(conn: &Connection) -> Result<AppSettings, String> {
    let mut settings = AppSettings::default();
    let mut stmt = conn
        .prepare("SELECT key, value FROM app_settings")
        .map_err(|e| format!("Không thể đọc cấu hình ứng dụng: {}", e))?;

    let rows = stmt
        .query_map([], |row| {
            Ok((row.get::<_, String>(0)?, row.get::<_, String>(1)?))
        })
        .map_err(|e| format!("Không thể đọc cấu hình ứng dụng: {}", e))?;

    for row in rows {
        let (key, val) = row.map_err(|e| format!("Lỗi đọc mục cấu hình: {}", e))?;
        match key.as_str() {
            "default_save_dir" => settings.default_save_dir = val,
            "auto_save_enabled" => settings.auto_save_enabled = val == "true",
            "auto_save_interval_minutes" => {
                if let Ok(mins) = val.parse::<u32>() {
                    settings.auto_save_interval_minutes = mins.clamp(1, 60);
                }
            }
            "create_backup_before_overwrite" => {
                settings.create_backup_before_overwrite = val == "true"
            }
            "compact_sidebar_by_default" => settings.compact_sidebar_by_default = val == "true",
            _ => {}
        }
    }
    Ok(settings)
}

pub fn save_settings_impl(conn: &Connection, settings: &AppSettings) -> Result<AppSettings, String> {
    let pairs = [
        ("default_save_dir", settings.default_save_dir.clone()),
        ("auto_save_enabled", settings.auto_save_enabled.to_string()),
        (
            "auto_save_interval_minutes",
            settings.auto_save_interval_minutes.clamp(1, 60).to_string(),
        ),
        (
            "create_backup_before_overwrite",
            settings.create_backup_before_overwrite.to_string(),
        ),
        (
            "compact_sidebar_by_default",
            settings.compact_sidebar_by_default.to_string(),
        ),
    ];

    let mut stmt = conn
        .prepare(
            "INSERT INTO app_settings (key, value) VALUES (?1, ?2)
             ON CONFLICT(key) DO UPDATE SET value = excluded.value",
        )
        .map_err(|e| format!("Không thể lưu cấu hình: {}", e))?;

    for (key, value) in pairs {
        stmt.execute(params![key, value])
            .map_err(|e| format!("Không thể lưu mục cấu hình '{}': {}", key, e))?;
    }

    get_settings_impl(conn)
}

pub fn list_templates_impl(conn: &Connection) -> Result<Vec<TemplateRecord>, String> {
    let mut stmt = conn
        .prepare(
            "SELECT id, title, description, module_type, category, standard_badge, preview_snippet, is_builtin
             FROM templates
             ORDER BY is_builtin DESC, rowid ASC",
        )
        .map_err(|e| format!("Không thể tải danh sách mẫu văn bản: {}", e))?;

    let rows = stmt
        .query_map([], |row| {
            Ok(TemplateRecord {
                id: row.get(0)?,
                title: row.get(1)?,
                description: row.get(2)?,
                module_type: row.get(3)?,
                category: row.get(4)?,
                standard_badge: row.get(5)?,
                preview_snippet: row.get(6)?,
                is_builtin: row.get::<_, i64>(7)? != 0,
            })
        })
        .map_err(|e| format!("Không thể đọc mẫu văn bản: {}", e))?;

    let mut list = Vec::new();
    for row in rows {
        list.push(row.map_err(|e| format!("Lỗi đọc bản ghi mẫu: {}", e))?);
    }
    Ok(list)
}

#[tauri::command]
pub fn db_get_recent_files(state: State<'_, DbState>) -> Result<Vec<RecentFileRecord>, String> {
    let conn = lock_conn(&state)?;
    get_recent_files_impl(&conn)
}

#[tauri::command]
pub fn db_upsert_recent_file(
    state: State<'_, DbState>,
    input: UpsertRecentFileInput,
) -> Result<Vec<RecentFileRecord>, String> {
    let conn = lock_conn(&state)?;
    upsert_recent_file_impl(&conn, input)
}

#[tauri::command]
pub fn db_remove_recent_file(
    state: State<'_, DbState>,
    path: String,
) -> Result<Vec<RecentFileRecord>, String> {
    let conn = lock_conn(&state)?;
    remove_recent_file_impl(&conn, &path)
}

#[tauri::command]
pub fn db_toggle_pin_recent_file(
    state: State<'_, DbState>,
    path: String,
) -> Result<Vec<RecentFileRecord>, String> {
    let conn = lock_conn(&state)?;
    toggle_pin_recent_file_impl(&conn, &path)
}

#[tauri::command]
pub fn db_clear_recent_files(state: State<'_, DbState>) -> Result<(), String> {
    let conn = lock_conn(&state)?;
    clear_recent_files_impl(&conn)
}

#[tauri::command]
pub fn db_get_settings(state: State<'_, DbState>) -> Result<AppSettings, String> {
    let conn = lock_conn(&state)?;
    get_settings_impl(&conn)
}

#[tauri::command]
pub fn db_save_settings(
    state: State<'_, DbState>,
    settings: AppSettings,
) -> Result<AppSettings, String> {
    let conn = lock_conn(&state)?;
    save_settings_impl(&conn, &settings)
}

#[tauri::command]
pub fn db_list_templates(state: State<'_, DbState>) -> Result<Vec<TemplateRecord>, String> {
    let conn = lock_conn(&state)?;
    list_templates_impl(&conn)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn setup_memory_db() -> Connection {
        let conn = Connection::open_in_memory().expect("open in-memory db");
        init_db(&conn).expect("init schema");
        conn
    }

    #[test]
    fn seeds_five_builtin_templates() {
        let conn = setup_memory_db();
        let templates = list_templates_impl(&conn).expect("list templates");
        assert_eq!(templates.len(), 5);
        assert!(templates.iter().any(|t| t.id == "nd30-cong-van"));
        assert!(templates.iter().any(|t| t.id == "xlsx-du-toan"));

        // Re-running init_db must be idempotent
        init_db(&conn).expect("re-init db");
        assert_eq!(list_templates_impl(&conn).expect("list again").len(), 5);
    }

    #[test]
    fn recent_files_crud_and_pin_ordering() {
        let conn = setup_memory_db();
        upsert_recent_file_impl(
            &conn,
            UpsertRecentFileInput {
                path: "D:\\Docs\\a.docx".to_string(),
                name: "a.docx".to_string(),
                file_type: "docx".to_string(),
                size_bytes: 1024,
            },
        )
        .expect("insert a");

        std::thread::sleep(std::time::Duration::from_millis(10));

        upsert_recent_file_impl(
            &conn,
            UpsertRecentFileInput {
                path: "D:\\Docs\\b.pdf".to_string(),
                name: "b.pdf".to_string(),
                file_type: "pdf".to_string(),
                size_bytes: 2048,
            },
        )
        .expect("insert b");

        let list = get_recent_files_impl(&conn).expect("list");
        assert_eq!(list.len(), 2);
        assert_eq!(list[0].name, "b.pdf");
        assert!(!list[0].exists);

        // Pin a.docx so it moves to the top
        let pinned_list = toggle_pin_recent_file_impl(&conn, "D:\\Docs\\a.docx").expect("pin a");
        assert_eq!(pinned_list[0].name, "a.docx");
        assert!(pinned_list[0].pinned);

        let after_remove = remove_recent_file_impl(&conn, "D:\\Docs\\b.pdf").expect("remove b");
        assert_eq!(after_remove.len(), 1);

        clear_recent_files_impl(&conn).expect("clear all");
        assert!(get_recent_files_impl(&conn).expect("empty list").is_empty());
    }

    #[test]
    fn settings_round_trip() {
        let conn = setup_memory_db();
        let defaults = get_settings_impl(&conn).expect("default settings");
        assert_eq!(defaults, AppSettings::default());

        let updated = AppSettings {
            default_save_dir: "D:\\VanBanNoiBo".to_string(),
            auto_save_enabled: false,
            auto_save_interval_minutes: 5,
            create_backup_before_overwrite: true,
            compact_sidebar_by_default: true,
        };
        let saved = save_settings_impl(&conn, &updated).expect("save settings");
        assert_eq!(saved, updated);
    }
}
