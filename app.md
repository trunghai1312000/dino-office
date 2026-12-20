# PROJECT SPECIFICATION: VN-OFFICE (OFFLINE DESKTOP SUITE)

> **Dành cho:** Antigravity (AI Coding Agent / Dev Environment)  
> **Mục tiêu:** Xây dựng bộ ứng dụng văn phòng nội bộ **full offline 100%** trên Windows (RAM 8–16GB, chỉ CPU), thay thế/mô phỏng các tính năng cốt lõi của OVOffice với hiệu năng nhẹ, giao diện chuyển đổi số hiện đại.

---

## 1. Tổng quan & Ràng buộc dự án

- **Tên dự án đề xuất:** `vn-office`
- **Phương án kiến trúc:** **Phương án 1** — Desktop app đóng gói bằng **Tauri v2** kết hợp các thư viện Open Source nhẹ ở Frontend và xử lý tác vụ nặng/tệp tin ở Backend **Rust**.
- **Định hướng giao diện:** **Hướng A — Digital Workspace** (gọn, sáng, dễ đọc, hiện đại theo hướng chuyển đổi số).
- **Môi trường mục tiêu:** Windows 10/11 (sử dụng WebView2 có sẵn), CPU văn phòng phổ thông, RAM 8–16GB, **không yêu cầu GPU**.
- **Chế độ hoạt động:** **Full Offline 100%** (không gọi API cloud, không đăng nhập, không tài khoản, không thanh toán, không telemetry).
- **Đối tượng sử dụng:** Nhân sự nội bộ công ty/cơ quan.

### Chỉ tiêu phi chức năng (NFR)
- **RAM sử dụng (idle / mở 1 tài liệu thường):** Mục tiêu `150MB – 350MB`.
- **Thời gian khởi động:** `< 2 giây`.
- **Kích thước bộ cài (`.msi` / `.exe`):** `15MB – 45MB`.
- **An toàn dữ liệu:** Auto-save nháp định kỳ & tạo bản sao lưu (`.bak`) trước khi ghi đè file gốc phức tạp.

---

## 2. Tech Stack Chi Tiết

### Desktop Shell & Backend
- **Tauri v2** (`@tauri-apps/api`, `@tauri-apps/plugin-fs`, `@tauri-apps/plugin-dialog`, `@tauri-apps/plugin-sql` hoặc `rusqlite`).
- **Rust** cho các lệnh hệ thống (`commands/`): đọc/ghi file lớn, xử lý PDF nặng, quản lý SQLite local (file gần đây, mẫu văn bản nội bộ).

### Frontend
- **React 18+**, **TypeScript**, **Vite**
- **Tailwind CSS** + **lucide-react** (bộ icon mảnh, đồng bộ)
- **Zustand** (quản lý state tab đang mở, file gần đây, settings)
- **Font chữ:** `Be Vietnam Pro` hoặc `Inter` (nhúng local để đảm bảo full offline 100%, hiển thị tiếng Việt sắc nét).

### Thư viện theo 3 Module cốt lõi
1. **Module DOCX (Soạn thảo văn bản & chuẩn Nghị định 30):**
   - Editor: `@tiptap/react`, `@tiptap/pm`, `@tiptap/starter-kit` (+ extension bảng biểu, căn lề, màu chữ, ảnh).
   - Import `.docx`: `mammoth`
   - Export `.docx`: `docx`
2. **Module XLSX (Bảng tính):**
   - Engine bảng tính: `Univer` (hoặc `Luckysheet` / bảng grid nhẹ tùy chỉnh nếu cần tối ưu RAM tối đa) — hỗ trợ công thức cơ bản (`SUM`, `AVERAGE`, `COUNT`, `IF`, `MIN`, `MAX`, `VLOOKUP`).
   - Import/Export `.xlsx`: `xlsx` (SheetJS) ở Frontend cho file nhỏ, và `calamine` (Rust) nếu cần đọc file lớn trên 10–20MB.
3. **Module PDF (Xem & Xử lý):**
   - Viewer: `pdfjs-dist` (PDF.js)
   - Xử lý (gộp/tách/xoay/chèn ảnh chữ ký): `pdf-lib` (JS) và/hoặc `lopdf` (Rust cho file nhiều trang).
   - Xuất DOCX/XLSX sang PDF: Dùng cơ chế print-to-PDF của WebView2 hoặc render canvas/HTML sang PDF offline.

---

## 3. Định hướng Giao diện (Hướng A — Digital Workspace)

### Bảng màu (Design Tokens)
- **Nền chính (App Background):** `#F8FAFC` (Slate-50)
- **Bề mặt (Cards / Panels / Editor Sheet):** `#FFFFFF`
- **Điểm nhấn chính (Primary - Chuyển đổi số):** `#2563EB` (Blue-600), hover `#1D4ED8`
- **Chữ chính (Text Primary):** `#0F172A` (Slate-900)
- **Chữ phụ (Text Secondary):** `#475569` (Slate-600)
- **Đường viền (Border):** `#E2E8F0` (Slate-200)
- **Trạng thái:** Success `#16A34A`, Warning `#D97706`, Danger `#DC2626`.

### Bố cục (Layout)
- **Sidebar trái (có thể thu gọn):**
  - Logo `VN-Office`
  - Nút nhanh: **Trang chủ / Gần đây**
  - 3 Module chính: **Soạn thảo (DOCX)**, **Bảng tính (XLSX)**, **Tài liệu (PDF)**
  - **Kho mẫu nội bộ** (Mẫu Nghị định 30, Công văn, Tờ trình, Biên bản...)
  - **Cài đặt** (Thư mục lưu mặc định, Auto-save, Theme)
- **Topbar gọn (1 hàng duy nhất):**
  - Tên tài liệu đang mở + trạng thái lưu (`Đã lưu` / `Chưa lưu`)
  - Thanh công cụ theo ngữ cảnh (Contextual Toolbar) của module đang mở — **không dùng Ribbon 2–3 tầng rườm rà**.
  - Các nút hành động chính bên phải: `Lưu`, `Xuất PDF`, `In`.
- **Workspace giữa:**
  - Hiển thị vùng làm việc (trang giấy A4 nền trắng nổi trên nền xám nhạt cho DOCX, grid tràn viền cho XLSX, viewer mượt kèm thumbnail trang bên trái cho PDF).

---

## 4. Đặc tả Chức năng từng Module

### 4.1. Trang chủ & Quản lý File Local
- Danh sách tài liệu mở gần đây (lưu trong SQLite local: tên file, đường dẫn, loại file, thời gian mở cuối).
- Nút **Mở file từ máy tính** (`.docx`, `.xlsx`, `.pdf`) và **Tạo mới từ mẫu**.
- Tự động kiểm tra nếu file không còn tồn tại ở đường dẫn cũ → hiển thị thông báo rõ ràng.

### 4.2. Module DOCX (Soạn thảo)
- Định dạng cơ bản: Font, cỡ chữ, đậm/nghiêng/gạch chân, màu chữ, căn lề, danh sách bullet/number, bảng biểu, chèn ảnh.
- Thiết lập trang in **A4 chuẩn** (lề trên/dưới/trái/phải đúng chuẩn văn bản hành chính).
- **Tính năng nổi bật (Templates NĐ30):** Cho phép tạo nhanh từ mẫu có sẵn (Quốc hiệu, Tiêu ngữ, Số/Ký hiệu, Ngày tháng, Nơi nhận, Chữ ký) với các trường điền nhanh.
- Import `.docx` → chỉnh sửa → Export `.docx` hoặc In/Xuất `.pdf`.

### 4.3. Module XLSX (Bảng tính)
- Tạo mới / Mở file `.xlsx`, hỗ trợ nhiều sheet (tabs ở dưới cùng).
- Nhập liệu, định dạng ô cơ bản (in đậm, màu nền, viền, căn lề, định dạng số/tiền tệ VNĐ/ngày tháng).
- Thanh công thức (Formula Bar) hỗ trợ các hàm văn phòng phổ biến (`SUM`, `AVERAGE`, `COUNT`, `IF`, `MIN`, `MAX`, `CONCAT`...).
- Import / Export `.xlsx` và xuất bảng hiện tại ra PDF.

### 4.4. Module PDF (Xem & Xử lý)
- Xem PDF mượt, hỗ trợ Zoom (50%–200%), xoay màn hình xem, nhảy nhanh tới số trang.
- Tìm kiếm văn bản trong PDF (nếu file có text layer).
- **Công cụ PDF offline:**
  - **Gộp PDF (Merge):** Chọn nhiều file PDF → sắp xếp thứ tự → gộp thành 1 file mới.
  - **Tách PDF (Split):** Tách theo khoảng trang (vd: `1-3, 5`).
  - **Xoay trang (Rotate):** Xoay 90°/180° từng trang hoặc toàn bộ file.
  - **Chèn ảnh/chữ ký:** Cho phép đặt ảnh PNG trong suốt lên trang PDF và xuất file mới.

---

## 5. Cấu trúc Thư mục Dự án

```text
vn-office/
├── src/
│   ├── assets/
│   │   ├── fonts/              # Font Be Vietnam Pro / Inter (offline)
│   │   └── templates/          # JSON/HTML mẫu văn bản Nghị định 30
│   ├── components/
│   │   ├── layout/             # AppShell, Sidebar, Topbar
│   │   └── ui/                 # Button, Modal, Toast, EmptyState
│   ├── modules/
│   │   ├── home/               # Dashboard, RecentFiles, TemplateGallery
│   │   ├── docx/               # TiptapEditor, DocxToolbar, ND30Templates, docxService.ts
│   │   ├── xlsx/               # SpreadsheetView, FormulaBar, xlsxService.ts
│   │   └── pdf/                # PdfViewer, PdfTools (Merge/Split/Rotate), pdfService.ts
│   ├── store/
│   │   └── useAppStore.ts      # Zustand: activeModule, openTabs, recentFiles, settings
│   ├── types/                  # TypeScript interfaces
│   ├── App.tsx
│   ├── main.tsx
│   └── index.css               # Tailwind & Design tokens
├── src-tauri/
│   ├── src/
│   │   ├── main.rs
│   │   ├── lib.rs
│   │   ├── commands/
│   │   │   ├── file_ops.rs     # Đọc/ghi file, backup .bak
│   │   │   ├── pdf_ops.rs      # Xử lý PDF nặng bằng lopdf (nếu cần)
│   │   │   └── db_ops.rs       # SQLite lưu lịch sử & settings
│   ├── Cargo.toml
│   └── tauri.conf.json
├── package.json
├── vite.config.ts
└── PROJECT_SPEC.md
```

---

## 6. Lộ trình Triển khai (Giai đoạn cho Antigravity)

- **Phase 1 — Foundation & Layout (Ưu tiên làm ngay):**
  - Khởi tạo dự án Tauri v2 + React + TypeScript + Tailwind CSS.
  - Dựng `AppShell` theo đúng Định hướng A (Sidebar thu gọn + Topbar gọn + Trang chủ).
  - Tích hợp Zustand store & Tauri dialog/fs để mở/lưu file trên máy.
  - Cài đặt **Lazy loading (`React.lazy` + `Suspense`)** cho 3 module để tối ưu RAM.
- **Phase 2 — Module PDF:**
  - Viewer bằng `pdfjs-dist` (worker đóng gói local, **không dùng CDN**).
  - Hoàn thiện 3 công cụ: Gộp, Tách, Xoay trang bằng `pdf-lib`.
- **Phase 3 — Module DOCX + Mẫu Nghị định 30:**
  - Tích hợp Tiptap với giao diện trang giấy A4.
  - Dựng 3–5 mẫu hành chính Việt Nam có sẵn (Công văn, Tờ trình, Quyết định, Biên bản họp).
  - Hoàn thiện import `.docx` (`mammoth`) & export `.docx` (`docx`).
- **Phase 4 — Module XLSX:**
  - Tích hợp bảng tính, thanh công thức cơ bản, multi-sheet.
  - Hoàn thiện import/export `.xlsx` bằng SheetJS.
- **Phase 5 — Tối ưu & Đóng gói:**
  - Kiểm thử trên máy cấu hình 8GB RAM, không internet.
  - Cấu hình `tauri.conf.json` (tên app, icon, bundle `.msi`/`.exe`) và build bản phát hành.

---

## 7. Hướng dẫn Kỹ thuật Quan trọng cho Antigravity (Rules)

1. **Tuyệt đối không dùng CDN:** Mọi font chữ, icon, worker (`pdf.worker.min.mjs`), CSS đều phải nằm local trong project để đảm bảo chạy **offline 100%**.
2. **Lazy Load từng Module:** Dùng `React.lazy()` cho `DocxModule`, `XlsxModule`, `PdfModule`. Không import đồng thời cả 3 thư viện nặng khi mở app.
3. **An toàn khi ghi file:** Khi lưu đè file `.docx`/`.xlsx`/`.pdf` đã tồn tại, luôn hỗ trợ tùy chọn/cơ chế tạo file tạm hoặc backup trước khi ghi.
4. **Ngôn ngữ giao diện:** 100% tiếng Việt tự nhiên, ngắn gọn, dễ hiểu cho nhân viên văn phòng.
5. **Xử lý lỗi thân thiện:** Mọi thao tác đọc/ghi file phải bọc `try/catch` và hiển thị thông báo (Toast) rõ ràng bằng tiếng Việt (không để app treo hoặc màn hình trắng).

---

## 8. Lệnh Khởi tạo Nhanh

```bash
# Tạo project Tauri v2 + React + TS
npm create tauri-app@latest vn-office -- --template react-ts
cd vn-office

# Cài đặt dependencies frontend cơ bản
npm install lucide-react zustand @tiptap/react @tiptap/pm @tiptap/starter-kit docx mammoth xlsx pdfjs-dist pdf-lib

# Cài đặt Tailwind CSS
npm install -D tailwindcss postcss autoprefixer
npx tailwindcss init -p

# Chạy môi trường dev
npm run tauri dev

# Build bộ cài Windows (.msi / .exe)
npm run tauri build
```