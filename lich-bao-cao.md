# Nhiệm vụ: thêm module "Lịch & Báo cáo" vào VN-Office

Làm theo 3 lượt. Xong mỗi lượt thì chạy `npx tsc --noEmit` và `npm run build`, báo cáo rồi DỪNG chờ tôi duyệt.

## Ràng buộc chung (áp dụng cho cả 3 lượt)
- Đọc trước `package.json` (phiên bản React, Tauri hay Electron, thư viện có sẵn), cơ chế theme, `useAppStore`, `App.tsx`, `Sidebar`, `Topbar`, `HomeDashboard`.
- Dùng lại hệ theme `default` / `vn` và token sáng/tối sẵn có, không tạo hệ mới.
- **Giữ nguyên phần họa tiết đã làm** (`ThemeArtwork.tsx`: dây điện ở Hero, trống đồng ở Empty State và `ThemeLoader`, Sidebar không họa tiết). Dây điện là ngoại lệ được phép chuyển động.
- Lượt này chỉ làm giao diện và `types.ts`: chưa làm SQLite, engine lặp, khay hệ thống. Không sửa lõi `docx/`, `xlsx/`, `pdf/`.
- Không hiển thị dữ liệu giả như dữ liệu thật. Đủ trạng thái `loading / empty / error`.
- Offline 100%, không tải gì từ CDN. Máy RAM 8–16GB chỉ có CPU: không `three`/WebGL, không thêm animation nền, tôn trọng `prefers-reduced-motion`.
- senui: thư mục `dino-office/senui-main` (repo: https://github.com/RinNguyens/senui). Chỉ copy component có thật, ghi nguồn MIT ở đầu file, chỉ dùng ở theme `vn`. Không có thư mục thì tự viết bản nhẹ và ghi rõ trong báo cáo.

## Lượt 1: khung điều hướng và Trang chủ
1. **Sidebar:** thêm `Lịch & Báo cáo` ngay dưới `Trang chủ`, có badge số kỳ quá hạn + sắp hạn (ẩn khi bằng 0).
2. **Nút bấm:** `+ Tạo mới` ở Topbar là nút chính duy nhất, mở menu `DOCX / XLSX / Lịch báo cáo` (thêm PDF chỉ khi app đã tạo được PDF trắng). `Mở tệp` ở Topbar và Hero chuyển thành nút phụ. Empty State đổi thành gợi ý kéo-thả tệp (nếu app chưa hỗ trợ kéo-thả thì dùng nút phụ `Tạo tài liệu đầu tiên`).
3. **Dễ đọc:** nới ô `Tìm nhanh`; chữ phụ đạt tương phản tối thiểu 4.5:1; làm nền thẻ đồng hồ đặc hơn.
4. **Đồng hồ:** tách component riêng bọc `React.memo`, bỏ giây, cập nhật theo phút, dừng khi `document.hidden`.
5. **Chip Hero:** `X tệp gần đây`, `Y mẫu của tôi`, `Z kỳ sắp hạn`.
6. **Hàng cuối:** `grid-cols-1 xl:grid-cols-[minmax(0,1fr)_340px]`. Trái là `Tài liệu mở gần đây` giữ nguyên chức năng; phải là widget `Báo cáo sắp tới hạn` (3–5 thẻ gọn: tên, loại, `Còn/Trễ X ngày`, icon đính kèm; nút `+ Tạo lịch`, link `Xem tất cả`).
7. Ở `1366×768`, thu gọn Hero và 3 thẻ ứng dụng để thấy được đầu widget mà không cần cuộn.

## Lượt 2: dữ liệu, Lịch, đầu mục định kỳ
1. `src/modules/reports/types.ts`: `ReportCategory`, `ReportRule`, `ReportOccurrence`, `ReportAttachment`, `ReminderSettings` và một interface adapter dữ liệu (bản tạm trả rỗng).
   - Đính kèm: vai trò `reference | template | output`; `storage_mode: copied | linked`.
   - Chu kỳ: `weekly | biweekly | monthly | quarterly | semiannual | yearly | custom`.
   - Né cuối tuần: `none | prev_friday | next_monday`. Mốc nhắc: `remind_days: number[]`.
   - Kỳ có `due_date`, `completed_at`, `snoozed_until`. Trạng thái `Quá hạn` và `Sắp hạn` (trong 7 ngày) được tính từ ngày, không lưu cứng.
   - Sửa quy tắc không làm đổi các kỳ đã hoàn thành.
2. **Tab `Lịch`:** `Tháng / Tuần / Danh sách`, điều hướng và nút `Hôm nay`, lọc theo loại và trạng thái, tìm kiếm. Ô ngày có chấm trạng thái kèm số lượng (không chỉ dựa vào màu). Bấm ngày mở Drawer: `Xem văn bản căn cứ`, `Bắt đầu làm từ mẫu`, `Đánh dấu hoàn thành`.
3. **Tab `Đầu mục định kỳ`:** danh sách quy tắc (tên, loại, chu kỳ, mốc nhắc, số file, trạng thái) với `Sửa / Tạm dừng / Nhân bản / Xem lịch sử`.
4. **Form tạo/sửa** (Drawer rộng), 4 nhóm có validate:
   - Thông tin chung: tên, loại (chọn hoặc tạo nhanh kèm màu), đơn vị nhận, ưu tiên, ghi chú.
   - Đính kèm 3 vai trò, chọn từ `Kho mẫu của tôi` hoặc từ máy, sao chép vào app hoặc chỉ liên kết.
   - Chu kỳ: ngày hạn hoặc cuối tháng, ngày bắt đầu/kết thúc, né cuối tuần.
   - Nhắc nhở: nhiều mốc trước hạn và giờ nhắc.

## Lượt 3: Dòng thời gian, Thống kê, nhắc việc
1. **Tab `Dòng thời gian`:** nhóm `Quá hạn` → `7 ngày tới` → `Trong tháng` → `Xa hơn`, mỗi kỳ chỉ nằm ở một nhóm. Theme `vn` dùng `timeline` của senui.
2. **Tab `Thống kê`:** lọc `Tháng / Quý / Năm`; 4 KPI (đầu mục theo dõi, tổng số kỳ, hoàn thành và % đúng hạn, cần xử lý gấp); 3 biểu đồ SVG nhẹ (donut trạng thái, cột chồng 12 tháng, thanh ngang theo loại); bảng đầu mục thường trễ.
3. **Banner nhắc việc:** "Có X báo cáo quá hạn, Y sắp tới hạn", nút `Xem ngay` và `Hoãn 1 ngày`. Ẩn khi không có gì.
4. **Cài đặt → Nhắc việc** (chỉ giao diện, để disabled kèm ghi chú "sắp có"): `Chạy nền khi đóng cửa sổ`, `Khởi động cùng máy`, `Thông báo hệ điều hành`.

## Hành vi chạy nền (cho giai đoạn backend, lượt này chỉ khai báo trong types)
- Đóng cửa sổ thì thu xuống khay hệ thống (mặc định bật, báo cho người dùng ở lần đầu). Menu khay có `Mở` và `Thoát hẳn`.
- `Khởi động cùng máy` mặc định tắt. Chỉ chạy một phiên bản app.
- Kiểm tra hạn khi mở app, khi máy thức dậy và định kỳ mỗi 15 phút; không nhắc trùng một mốc.
- Máy tắt hoặc app đã thoát thì gộp các nhắc bị lỡ, báo một lần ở lần mở sau.

## Báo cáo sau mỗi lượt
Danh sách file sửa/tạo; component senui đã copy (có dùng `motion` không); phần còn chờ nối backend; kết quả kiểm tra ở `1366×768` và `1920×1080`, cả sáng và tối, cả hai theme.
