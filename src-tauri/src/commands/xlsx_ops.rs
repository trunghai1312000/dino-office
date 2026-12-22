use super::trusted_paths::TrustedPaths;
use std::sync::Mutex;
use tauri::State;
use xlsx_sidecar::protocol::{Command, Engine, Request};

pub struct XlsxEngineState(pub Mutex<Engine>);

#[tauri::command]
pub fn xlsx_backend_info() -> serde_json::Value {
    serde_json::json!({
        "engine": "xlsx-engine (calamine + ironcalc)",
        "formats": ["xlsx", "xls", "ods"],
        "ready": true
    })
}

// Deserialize with the very same schema as Engine::handle_line. An exhaustive
// match makes new commands require an explicit access decision here.
fn validate_request(trusted: &TrustedPaths, json: &str) -> Result<(), String> {
    let request: Request =
        serde_json::from_str(json).map_err(|_| "Yêu cầu bảng tính không hợp lệ.")?;
    match request.command {
        Command::Open { path, .. }
        | Command::ArchiveManifest { path }
        | Command::ScanEntries { path, .. }
        | Command::RecalcCells { path, .. }
        | Command::ListExternalLinks { path }
        | Command::ReadExternalLinkUsage { path } => {
            trusted.read(&path)?;
        }
        Command::ConvertWorkbook { path, target_path } => {
            trusted.read(&path)?;
            trusted.write(&target_path)?;
        }
        Command::SaveArchive {
            source_path,
            target_path,
            replacements,
            additions,
            stream_patches,
            removals: _,
        } => {
            trusted.read(&source_path)?;
            trusted.write(&target_path)?;
            for entry in replacements.iter().chain(&additions) {
                trusted.read(&entry.content_path)?;
            }
            for patch in stream_patches {
                trusted.read(&patch.patch_path)?;
            }
        }
        // These unused sidecar operations imply additional, unselected paths.
        // File grants never authorize outputDir/entry-N.bin or linked workbooks.
        Command::ReadEntries {
            path,
            output_dir: _,
            entries: _,
        } => {
            trusted.read(&path)?;
            return Err("Không được giải nén vào thư mục do giao diện chỉ định.".into());
        }
        Command::UpdateExternalLinks { path } | Command::ReadExternalLinks { path } => {
            trusted.read(&path)?;
            return Err("Không được truy cập tệp liên kết ngoài bảng tính.".into());
        }
        Command::ReadRange { .. }
        | Command::Close { .. }
        | Command::ReadMedia { .. }
        | Command::ReadFormulaCells { .. }
        | Command::FindCells(_)
        | Command::FilterRows(_)
        | Command::ReadRowOutline { .. }
        | Command::Cancel { .. } => (),
    }
    Ok(())
}

#[tauri::command]
pub fn xlsx_engine_call(
    trusted: State<'_, TrustedPaths>,
    state: State<'_, XlsxEngineState>,
    request_json: String,
) -> Result<String, String> {
    let mut engine = state
        .0
        .lock()
        .map_err(|_| "Không thể truy cập engine bảng tính Rust.".to_string())?;
    validate_request(&trusted, &request_json)?;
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
        let resp = engine
            .handle_line("not-json")
            .expect("sync response expected");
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

    fn check(trust: &TrustedPaths, mut input: serde_json::Value) -> Result<(), String> {
        input["version"] = 1.into();
        input["requestId"] = "check".into();
        validate_request(trust, &input.to_string())
    }

    #[test]
    fn reject_unselected_inputs_in_each_workbook_command() {
        use serde_json::json;
        let trust = TrustedPaths::default();
        let path = std::env::temp_dir().join("other.xlsx");
        for name in [
            "open",
            "archive_manifest",
            "read_entries",
            "scan_entries",
            "convert_workbook",
            "recalc_cells",
            "read_external_links",
            "update_external_links",
            "list_external_links",
            "read_external_link_usage",
        ] {
            let input = json!({"command":name,"path":path,"entries":[],"needle":"x",
                "targetPath":path,"outputDir":path});
            assert_eq!(
                check(&trust, input).unwrap_err(),
                super::super::trusted_paths::NOT_SELECTED,
                "{name}"
            );
        }
        assert!(validate_request(&trust, "not-json").is_err());
        assert!(check(&trust, json!({"command":"close","sessionId":"test"})).is_ok());
    }

    #[test]
    fn validate_all_save_fields_and_reject_implicit_access() {
        use serde_json::json;
        let db = rusqlite::Connection::open_in_memory().unwrap();
        crate::commands::db_ops::init_db(&db).unwrap();
        let base = std::env::temp_dir();
        let source = base.join(format!("test-source-{}.xlsx", std::process::id()));
        let target = base.join("test-target.xlsx");
        let other = base.join("unselected.xlsx");
        let fixture = std::fs::File::create_new(&source).unwrap();
        let trust = TrustedPaths::default();
        trust.selected(&db, &source, false).unwrap();
        trust.selected(&db, &target, true).unwrap();
        assert!(check(&trust, json!({"command":"open","path":source})).is_ok());
        let save = json!({"command":"save_archive", "sourcePath":source,"targetPath":target,
            "replacements":[], "additions":[], "removals":[]});
        assert!(check(&trust, save.clone()).is_ok());
        for key in [
            "sourcePath",
            "targetPath",
            "replacements",
            "additions",
            "streamPatches",
        ] {
            let mut bad = save.clone();
            bad[key] = match key {
                "streamPatches" => json!([{"name":"x","patchPath":other}]),
                "replacements" | "additions" => json!([{"name":"x","contentPath":other}]),
                _ => json!(other),
            };
            assert_eq!(
                check(&trust, bad).unwrap_err(),
                super::super::trusted_paths::NOT_SELECTED,
                "{key}"
            );
        }
        assert!(check(
            &trust,
            json!({"command":"convert_workbook","path":source,"targetPath":other})
        )
        .is_err());
        for command in [
            "read_entries",
            "read_external_links",
            "update_external_links",
        ] {
            assert!(check(
                &trust,
                json!({"command":command,"path":source,"entries":[],"outputDir":base})
            )
            .is_err());
        }
        drop(fixture);
        std::fs::remove_file(source).unwrap();
    }
}
