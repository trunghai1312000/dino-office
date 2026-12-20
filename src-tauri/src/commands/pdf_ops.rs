use serde::Serialize;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PdfBackendInfo {
    pub ready: bool,
    pub phase: String,
    pub engine: String,
    pub message: String,
}

#[tauri::command]
pub fn pdf_backend_info() -> PdfBackendInfo {
    PdfBackendInfo {
        ready: true,
        phase: "Phase 2".to_string(),
        engine: "pdfjs-dist (local worker) + pdf-lib".to_string(),
        message: "Module PDF offline đã sẵn sàng: xem mượt, tìm kiếm văn bản, gộp, tách, xoay trang và chèn ảnh chữ ký.".to_string(),
    }
}
