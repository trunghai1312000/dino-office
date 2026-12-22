use std::sync::Mutex;
use tauri::State;
use xlsx_sidecar::protocol::Engine;

pub struct XlsxEngineState(pub Mutex<Engine>);

#[tauri::command]
pub fn xlsx_backend_info() -> serde_json::Value {
    serde_json::json!({
        "engine": "xlsx-engine (calamine + ironcalc)",
        "formats": ["xlsx", "xls", "ods"],
        "ready": true
    })
}

#[tauri::command]
pub fn xlsx_engine_call(
    state: State<'_, XlsxEngineState>,
    request_json: String,
) -> Result<String, String> {
    let mut engine = state
        .0
        .lock()
        .map_err(|_| "Không thể truy cập engine bảng tính Rust.".to_string())?;
    engine
        .handle_line(&request_json)
        .ok_or_else(|| "Engine bảng tính không trả về phản hồi đồng bộ.".to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn engine_handles_invalid_json_gracefully() {
        let mut engine = Engine::new();
        let resp = engine.handle_line("not-json").expect("sync response expected");
        let parsed: serde_json::Value = serde_json::from_str(&resp).unwrap();
        assert_eq!(parsed["ok"], serde_json::json!(false));
        assert_eq!(parsed["error"]["code"], serde_json::json!("invalid_json"));
    }

    #[test]
    fn engine_reports_missing_file_cleanly() {
        let mut engine = Engine::new();
        let req = serde_json::json!({
            "version": 1,
            "requestId": "test-open-missing",
            "command": "open",
            "path": "D:/definitely-missing-vn-office-file.xlsx"
        });
        let resp = engine
            .handle_line(&req.to_string())
            .expect("sync response expected");
        let parsed: serde_json::Value = serde_json::from_str(&resp).unwrap();
        assert_eq!(parsed["ok"], serde_json::json!(false));
    }
}
