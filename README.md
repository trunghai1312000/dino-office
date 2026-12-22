# VN-Office

Bộ ứng dụng văn phòng máy tính trên **Windows** (**Tauri v2 + Rust + React 19 + TypeScript + Vite + Tailwind CSS**) hoạt động hoàn toàn cục bộ, hỗ trợ soạn thảo văn bản (`.docx`), bảng tính (`.xlsx/.xls/.ods`), xem & xử lý PDF (`.pdf`), **Kho mẫu của tôi**, và module **Lịch & Báo cáo**.

---

## Tính năng nổi bật

### 1. Soạn thảo văn bản (`.docx`)
- **Ribbon 8 tab đầy đủ** (`Tệp | Trang đầu | Chèn | Vẽ | Thiết kế | Bố cục | Tham chiếu | Xem lại | Xem`), thu gọn/mở rộng được.
- **Trình soạn thảo Tiptap v3 (`3.35.3`, MIT)** kết hợp bộ **OOXML `docx-engine`** (Apache-2.0):
  - Hiển thị phân trang thật theo khổ giấy & lề `<w:sectPr>` (`pgSz`/`pgMar`), kế thừa `styles.xml` (`basedOn`), giữ khoảng trắng liên tiếp, đường kẻ ngang tiêu ngữ.
  - **Thước kẻ ngang 2 chế độ** (Văn bản & Bảng): chỉnh thụt dòng đầu/treo/lề trái/phải, Tab Stops kèm dot leader, kéo `w:tblInd` âm độc lập từng bảng và tay cầm `✥`.
  - **Định dạng & Thiết kế:** Visual Style Gallery, bộ màu/phông chữ, Watermark, màu/viền trang, Borders & Shading, Drop Cap, Ngày/Giờ tiếng Việt, bộ icon SVG cục bộ.
  - **Tham chiếu & Bảng:** Mục lục tự động (Auto TOC), Footnote/Endnote, Bookmark, Caption, Trích dẫn & Tài liệu tham khảo, công thức bảng chuẩn Word (`=SUM(ABOVE)`/`LEFT`/`A1:B3`/`IF`...), sắp xếp bảng tiếng Việt, phương trình (MathML Core offline).
  - **Xem lại & Vẽ mực:** Bút mực/dạ quang/tẩy nét Bézier, Track Changes (3 chế độ hiển thị, bảo vệ bộ gõ tiếng Việt IME), Bình luận (`word/comments.xml`), So sánh 2 tài liệu, Bảo vệ tài liệu (SHA-512).
  - **Trộn thư & Header/Footer:** Mail Merge từ CSV/TSV/XLSX (xuất `.docx` gộp hoặc `.zip` hàng loạt), Header/Footer 3 biến thể (*Trang đầu / Mặc định-Lẻ / Trang chẵn*), vá ô bảng giữ nguyên byte XML.

### 2. Bảng tính điện tử (`.xlsx`, `.xls`, `.ods`)
- **Univer `0.25.1` (Apache-2.0)** kèm gói ngôn ngữ chính thức **`vi-VN`** và lõi **Rust `xlsx-engine`** (`calamine` + `ironcalc`, chế độ `single-thread`).
- **Ribbon 7 tab chuẩn bảng tính** (`Trang đầu | Chèn | Bố cục trang | Công thức | Dữ liệu | Xem lại | Xem`), Status Bar thống kê (*Đếm / Tổng / TB / Min / Max*), phím tắt `Ctrl+1`, `Ctrl+G`, `Ctrl+Alt+V`.
- **Công thức & Dữ liệu:** Trình quản lý tên (`Name Manager`), Chèn hàm, dò tiền nhiệm/phụ thuộc (`Trace Arrows`), Xóa trùng lặp, Fill Series, Goal Seek, Data Table, Subtotal, Consolidate, Outline 7 cấp.
- **Biểu đồ, Pivot & Bảo toàn style:** 9 loại biểu đồ SVG (xuất SVG), Pivot Table & Field Pane, 6 hình khối kéo/resize, Threaded Comments, Bảo vệ trang tính (SHA-256), Header/Footer & Xem trước in (`PageLayoutView`), **vá XML `<sheetData>` giữ nguyên style/charts/pivotTables gốc**.

### 3. Xem & xử lý tài liệu PDF (`.pdf`)
- **Ribbon 5 tab** (`Xem | Chú thích | Biểu mẫu | Tổ chức & Chuyển đổi | Công cụ Pro`), chế độ Ban đêm (*Night Mode*).
- **Chú thích, Ký tên, Bôi đen & Form:** Highlight/Underline/Strikeout, Pen/Highlighter/Eraser, Sticky Notes, Hộp thoại chữ ký (Vẽ tay / Gõ chữ / Tải ảnh), Quét & đốt hộp đen vĩnh viễn (CCCD/CMND, SĐT, Email, Ngày), đọc/ghi/tạo AcroForm.
- **Công cụ Pro:** Gộp, tách, xoay trang, Con dấu/Watermark/Header-Footer tiếng Việt (Canvas 2×), Bates Numbering, Crop lề (mm), Đo khoảng cách theo tỉ lệ, So sánh 2 PDF, Đính kèm tệp, Thuộc tính & Xóa thông tin cá nhân.
- **Chuyển đổi PDF → Word (`.docx`) / Excel (`.xlsx`) & OCR tiếng Việt cục bộ:**
  - Chọn **Xem trước trong Word** để xem và chỉnh sửa bản nháp trong VN-Office. Khi nhấn **Lưu** hoặc **Ctrl+S**, trình duyệt tải xuống tệp DOCX và ứng dụng desktop cho chọn nơi lưu.
  - Bộ nhận diện **PaddleOCR `PP-OCRv5_mobile_det_onnx`** + **VieSVTR `viesvtr_v7.onnx`** (229 ký tự Việt CTC) chạy bằng `onnxruntime-web/wasm` (kèm lọc mực con dấu đỏ và dự phòng `tesseract.js`).
  - Phân tích bố cục văn bản hành chính Việt Nam (bảng tiêu đề 2 cột 40/60, phụ đề nhiều dòng, bảng chữ ký không viền, đoạn văn căn đều) & chuẩn hóa chính tả tiếng Việt (`NFC`, vị trí dấu thanh).

### 4. Lịch & Báo cáo định kỳ *(UI hoàn chỉnh Lượt 1–3)*
- **Tab `Lịch`:** Chế độ `Tháng / Tuần / Danh sách`, điều hướng `Hôm nay`, lọc loại/trạng thái & tìm kiếm; ô ngày hiện chip công việc + số lượng kèm chấm trạng thái và ngày Âm lịch; **Drawer chi tiết ngày** kèm pha trăng (`MoonPhase`), con dấu trạng thái (`StatusStamp`), nút *Xem văn bản căn cứ / Bắt đầu làm từ mẫu / Hoãn 1 ngày / Hoàn thành riêng từng kỳ*.
- **Tab `Đầu mục định kỳ`:** Tạo/sửa/xóa (có xác nhận)/tạm dừng/tiếp tục/nhân bản/xem lịch sử; engine sinh đầy đủ kỳ lặp xuyên suốt (`weekly`, `biweekly`, `monthly`, `quarterly`, `semiannual`, `yearly`, `custom`, hỗ trợ ngày cuối tháng & né cuối tuần); bất biến **sửa quy tắc không làm đổi các kỳ đã hoàn thành**.
- **Tab `Dòng thời gian`:** 4 nhóm tách biệt (`Quá hạn` → `7 ngày tới` → `Trong tháng` → `Xa hơn`), dùng `Timeline` (MIT, SenUI) ở chủ đề **Việt Nam**.
- **Tab `Thống kê`:** Lọc `Tháng / Quý / Năm`, 4 KPI, 3 biểu đồ SVG nhẹ (Donut trạng thái / `ActivityRings`, Cột chồng 12 tháng, Thanh ngang theo loại) và bảng *Đầu mục thường trễ*.
- **Banner nhắc việc & Cài đặt:** Banner cảnh báo dưới Topbar (*Xem ngay* / *Hoãn 1 ngày*); mục **Cài đặt → Nhắc việc** sẵn giao diện chờ nối backend.
- *Lưu ý:* Phần lưu trữ SQLite bền vững, sao chép tệp vật lý, khay hệ thống và thông báo Windows sẽ được triển khai ở giai đoạn backend tiếp theo (hiện dữ liệu thao tác trong phiên lưu tạm trong RAM).

### 5. Giao diện, Chủ đề Việt Nam & Tiện ích
- **Chế độ Sáng / Tối** toàn ứng dụng (trang giấy Word/PDF luôn giữ nền trắng rõ nét).
- **2 Chủ đề (`Mặc định` & `Việt Nam`):** Chủ đề **Việt Nam** tích hợp các component MIT từ **SenUI** (`BronzeDrum`, `PowerLines`, `MoonPhase`, `StatusStamp`, `Timeline`, `ActivityRings`) bố trí tách vùng không chồng chéo, kèm **đồng hồ phút (`React.memo`, dừng khi ẩn tab) + ngày Dương + Âm lịch Việt Nam** trên Trang chủ.
- **Magnify Dock:** Thanh bên thu gọn (`Ctrl+B`) dạng dock nổi có hiệu ứng phóng to icon theo chuột và tooltip hiển thị số tab/cảnh báo.
- **Tìm nhanh (`Ctrl+K` / `Ctrl+Shift+K`):** Tìm tiếng Việt không dấu trong lệnh nhanh, tài liệu mở gần đây và mẫu của tôi.
- **Kho mẫu của tôi:** Tự lưu văn bản đang soạn hoặc nhập tệp `.docx` làm mẫu, đặt tên, phân loại, tìm kiếm và dùng lại nhanh.
- **Trợ lý AI cục bộ** hiện tắt và chưa phát hành. Dịch vụ chỉ cho phép kết nối về chính máy đang chạy ứng dụng, mặc định tại `127.0.0.1`. [Mã kiểm tra địa chỉ](src/services/localAiService.ts) cũng chấp nhận `localhost` và `[::1]`.

---

## Cấu trúc thư mục chính

```text
dino-office/
├── src/
│   ├── App.tsx                  # Lazy-load 4 module chính (reports, docx, xlsx, pdf)
│   ├── store/useAppStore.ts     # Zustand store (tabs, settings, theme, visualTheme, reportsOverview)
│   ├── components/
│   │   ├── layout/              # AppShell, Sidebar (+ Magnify Dock), Topbar
│   │   ├── sen/                 # Component MIT từ SenUI (bronze-drum, power-lines, moon-phase, status-stamp, timeline, activity-rings)
│   │   └── ui/                  # ThemeArtwork, HomeClockWidget, CommandPalette, SpotlightCard, Modal, Toast, EmptyState
│   ├── engines/                 # Pure-TS OOXML engines (zip-gate, pptx-helpers, docx-engine)
│   ├── ui-core/                 # i18n & UI primitives (non-AI)
│   ├── modules/
│   │   ├── home/                # HomeDashboard, RecentFilesList, TemplateGallery, SettingsView
│   │   ├── reports/             # Module Lịch & Báo cáo (types, reportDateUtils, Calendar/Rules/Timeline/Stats, ReminderBanner)
│   │   ├── docx/                # Soạn thảo DOCX (Tiptap v3 + docxEngineBridge + Ribbon 8 tab)
│   │   ├── xlsx/                # Bảng tính XLSX (Univer 0.25.1 vi-VN + Rust xlsx-engine + Ribbon 7 tab)
│   │   ├── pdf/                 # Xem & xử lý PDF (pdfjs-dist + pdf-lib + ONNX/Tesseract OCR)
│   │   └── ai/                  # Khung UI Trợ lý AI (đang để "Bản cập nhật sau")
│   ├── services/                # tauriBridge, fileService, userTemplatesStore, documentBufferStore, localAiService
│   └── utils/                   # vietnameseCalendar.ts (thuật toán Âm lịch Hồ Ngọc Đức)
├── src-tauri/
│   ├── src/commands/            # db_ops.rs, file_ops.rs, trusted_paths.rs, file_selection.rs, xlsx_ops.rs
│   └── crates/xlsx-engine/      # Crate Rust (calamine + ironcalc)
├── public/ocr/                  # Asset OCR cục bộ (PP-OCRv5 det, VieSVTR rec_vi, ORT WASM, Tesseract fallback)
├── docs/ROADMAP.md              # Lộ trình phát triển chi tiết
├── docs/HANDOFF.md              # Trạng thái kỹ thuật và công việc tiếp theo
├── docs/LFS.md                  # Quản lý model OCR
├── vendor/                      # Gói SheetJS 0.20.3 cài từ đĩa
├── LICENSE                      # Điều khoản sử dụng nội bộ, phi thương mại
└── THIRD_PARTY_NOTICES.md       # Ghi công bản quyền mã nguồn mở
```

---

## Cài đặt & phát triển

### Yêu cầu
- Node.js 22 và npm để dùng cùng phiên bản chính với CI.
- Git LFS để lấy các tệp OCR đã chuyển sang LFS. Xem [hướng dẫn tải và kiểm tra dữ liệu](docs/LFS.md).
- Rust toolchain (MSVC trên Windows) + các phụ thuộc build của Tauri v2 (khi chạy bản desktop)

### Các lệnh thường dùng
```powershell
# Cài theo package-lock.json, bao gồm gói SheetJS trong vendor/
npm ci

# Chạy giao diện dev (Vite)
npm run dev

# Chạy ứng dụng desktop (Tauri v2)
npm run tauri dev

# Kiểm tra TypeScript, unit test và build frontend
npm run typecheck
npm test
npm run build

# Chạy test Rust của ứng dụng. Thêm --offline nếu đã có đủ crate trong cache.
cargo test --manifest-path src-tauri/Cargo.toml --locked
```

Có thể thử chuyển PDF sang Word, sửa bản nháp và tải DOCX ngay tại `http://localhost:1420`. Nếu Vite báo `ENOENT` cho gói đã gỡ sau khi cập nhật thư viện, hãy lưu tài liệu đang sửa, dừng máy chủ dev rồi chạy `npm run dev -- --force` và tải lại trang.

Để thử hộp thoại lưu của Windows, dừng máy chủ Vite đang chạy rồi dùng `npm run tauri dev`. Lệnh này tự khởi động Vite trên cùng cổng 1420.

---

## Giấy phép & ghi công

VN-Office dùng **nội bộ, phi thương mại**. [Giấy phép của dự án](LICENSE) cấm bán lại và phân phối thương mại mã nguồn do dự án phát triển. Các thư viện, phông chữ và model giữ giấy phép riêng. Model nhận dạng chữ [VieSVTR v7](https://huggingface.co/ngocthua830/viesvtr) của MLCV Lab, University of Information Technology (VNU-HCM) dùng [CC BY-NC 4.0](https://creativecommons.org/licenses/by-nc/4.0/). Xem [ghi công và giấy phép bên thứ ba](THIRD_PARTY_NOTICES.md).

## Tài liệu liên quan

- [Bàn giao kỹ thuật](docs/HANDOFF.md)
- [Lộ trình phát triển](docs/ROADMAP.md)
- [Quản lý dữ liệu OCR bằng Git LFS](docs/LFS.md)
- [Quy trình kiểm tra trên Windows](.github/workflows/ci.yml)

## Lộ trình tiếp theo
- **Lịch & Báo cáo — Backend:** SQLite bền vững, sao chép/mở tệp đính kèm vật lý, thu xuống khay hệ thống (`Mở / Thoát hẳn`), chạy nền, khởi động cùng Windows, kiểm tra hạn khi mở/thức dậy/mỗi 15 phút và thông báo hệ điều hành.
- **Trợ lý AI:** Kích hoạt lại giao diện `LocalAiDrawer` & cấu hình khi sẵn sàng.
