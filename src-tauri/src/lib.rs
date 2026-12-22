mod commands;

use commands::{file_selection, trusted_paths::TrustedPaths};
use rusqlite::Connection;
use std::fs;
use tauri::{Emitter, Manager, WindowEvent};

use commands::db_ops::{self, DbState};
use commands::xlsx_ops::XlsxEngineState;
use commands::{file_ops, pdf_ops, xlsx_ops};

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .setup(|app| {
            let app_data_dir = app
                .path()
                .app_data_dir()
                .map_err(|e| format!("Không thể lấy thư mục dữ liệu ứng dụng: {}", e))?;

            if !app_data_dir.exists() {
                fs::create_dir_all(&app_data_dir)
                    .map_err(|e| format!("Không thể tạo thư mục dữ liệu ứng dụng: {}", e))?;
            }

            file_ops::cleanup_draft_temps(&app_data_dir);
            let db_path = app_data_dir.join("vn_office.db");
            let conn = Connection::open(&db_path)
                .map_err(|e| format!("Không thể mở cơ sở dữ liệu SQLite nội bộ: {}", e))?;

            db_ops::init_db(&conn)
                .map_err(|e| format!("Không thể khởi tạo lược đồ SQLite: {}", e))?;

            app.manage(TrustedPaths::load(&conn)?);
            app.manage(file_selection::PendingFiles::default());
            app.manage(DbState(std::sync::Mutex::new(conn)));
            app.manage(XlsxEngineState(std::sync::Mutex::new(
                xlsx_sidecar::protocol::Engine::new(),
            )));
            let args = std::env::args_os()
                .skip(1)
                .map(std::path::PathBuf::from)
                .filter_map(|path| std::path::absolute(path).ok());
            file_selection::enqueue(app.handle(), args);
            Ok(())
        })
        .on_window_event(|window, event| {
            if let WindowEvent::DragDrop(tauri::DragDropEvent::Drop { paths, .. }) = event {
                file_selection::enqueue(window.app_handle(), paths.iter().cloned());
                let _ = window.emit("documents-ready", ());
            }
        })
        .invoke_handler(tauri::generate_handler![
            file_selection::take_pending_files,
            file_selection::select_document,
            file_selection::select_pdfs,
            file_selection::select_save_path,
            file_selection::select_folder,
            file_selection::reveal_selected_file,
            file_ops::check_file_exists,
            file_ops::read_file_bytes,
            file_ops::write_file_safe,
            file_ops::save_autosave_draft,
            file_ops::load_autosave_draft,
            file_ops::clear_autosave_draft,
            file_ops::get_default_documents_dir,
            db_ops::db_get_recent_files,
            db_ops::db_upsert_recent_file,
            db_ops::db_remove_recent_file,
            db_ops::db_toggle_pin_recent_file,
            db_ops::db_clear_recent_files,
            db_ops::db_get_settings,
            db_ops::db_save_settings,
            db_ops::db_list_templates,
            pdf_ops::pdf_backend_info,
            xlsx_ops::xlsx_backend_info,
            xlsx_ops::xlsx_engine_call,
        ])
        .run(tauri::generate_context!())
        .expect("Lỗi khởi chạy ứng dụng VN-Office");
}
