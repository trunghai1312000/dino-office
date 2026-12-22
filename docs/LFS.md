# Quản lý tệp OCR bằng Git LFS

[.gitattributes](../.gitattributes) áp dụng Git LFS cho `*.onnx`, `*.wasm` và `*.traineddata.gz`. Trong [public/ocr](../public/ocr/), quy tắc này bao gồm hai model ONNX, một tệp WASM và hai bộ dữ liệu ngôn ngữ. Các tệp `.wasm.js`, từ điển tiếng Việt và gói SheetJS `.tgz` vẫn do Git quản lý trực tiếp.

## Lấy dữ liệu khi phát triển

Cài Git LFS trên máy, mở PowerShell tại thư mục gốc repo rồi chạy các lệnh sau khi còn kết nối mạng.

```powershell
git lfs version
git lfs install --local
git lfs pull
git lfs ls-files
git lfs fsck
```

Kiểm tra `public/ocr/paddle/rec_vi.onnx` có dung lượng khoảng 30,7 MB trước khi build. Nếu tệp chỉ có vài dòng bắt đầu bằng `version https://git-lfs.github.com/spec/v1`, máy đang giữ con trỏ. Hãy kiểm tra quyền truy cập kho LFS, chạy lại `git lfs pull` rồi build lại. Ứng dụng dùng dữ liệu trên máy khi chạy.

## Đưa tệp hiện tại vào LFS mà giữ nguyên các commit cũ

Thêm quy tắc theo dõi không tự chuyển những blob đã nằm trong lịch sử. Trước khi chuyển, `git lfs ls-files` có thể trả về danh sách trống và Git có thể báo các tệp OCR đã thay đổi dù nội dung trên đĩa vẫn như cũ.

Khi đã sẵn sàng, kiểm tra các thay đổi khác và chỉ đưa những tệp cần thiết vào vùng chờ commit. Các lệnh dưới đây giả định bạn đang ở nhánh `main` và đã thiết lập Git LFS.

```powershell
git status --short --branch
git add .gitattributes
git add --renormalize -- "*.onnx" "*.wasm" "*.traineddata.gz"
git diff --cached --stat
git lfs status
```

Sau khi kiểm tra vùng chờ, bạn có thể tạo commit. Chỉ chạy lệnh push nếu muốn cập nhật kho từ xa.

```powershell
git commit -m "Track OCR assets with Git LFS"
git lfs ls-files
git lfs fsck
git push origin main
```

Các bản cũ vẫn chứa tệp nhị phân ban đầu. Có thể dừng tại đây nếu không cần thu gọn lịch sử.

## Tùy chọn chuyển cả lịch sử của main

**Thao tác này viết lại lịch sử và đổi hash của các commit bị ảnh hưởng cùng các commit kế tiếp.** Trao đổi với cộng tác viên, tạm dừng push và kiểm tra quyền ghi đè nhánh, dung lượng cùng hạn mức LFS. Các nhánh khác, thẻ và chữ ký commit cần được xem xét riêng. Ví dụ dưới đây chỉ cập nhật `refs/heads/main`.

### 1. Kiểm tra và sao lưu

Hoàn tất các commit hiện tại. Dùng bản sao repo riêng nếu có thể. Chỉ tiếp tục khi cây làm việc sạch, nhánh hiện tại là `main` và không thiếu commit từ `origin/main`.

```powershell
git switch main
git fetch origin
git status --short --branch
git log --oneline main..origin/main
$oldMain = git rev-parse refs/remotes/origin/main
git bundle create ../vn-office-before-lfs.bundle --all
git bundle verify ../vn-office-before-lfs.bundle
git lfs migrate info --include-ref=refs/heads/main --include="*.onnx,*.wasm,*.traineddata.gz"
```

Dừng nếu bất kỳ lệnh nào lỗi hoặc nếu `git log` liệt kê commit chưa đồng bộ. Bundle chỉ sao lưu các đối tượng Git. Nếu đã dùng LFS, sao lưu riêng các đối tượng LFS hiện có. Giữ biến `$oldMain` trong cùng phiên PowerShell để kiểm tra nhánh từ xa khi push.

### 2. Chuyển dữ liệu và kiểm tra

```powershell
git lfs migrate import --include-ref=refs/heads/main --include="*.onnx,*.wasm,*.traineddata.gz"
git lfs ls-files
git lfs fsck
git status --short --branch
npm test
npm run build
```

Xác nhận đủ tệp OCR và thử nhận dạng một trang PDF tiếng Việt khi máy không kết nối mạng. Nếu có lỗi, giữ nguyên nhánh từ xa và dùng bản sao lưu để đối chiếu.

### 3. Cập nhật kho từ xa khi đã thống nhất

```powershell
git lfs push --all origin main
if ($LASTEXITCODE -ne 0) { throw "Chưa tải đủ dữ liệu LFS." }
git push "--force-with-lease=refs/heads/main:$oldMain" origin main:main
```

Nếu Git từ chối vì nhánh từ xa đã thay đổi, dừng để đồng bộ với nhóm. Sau khi push thành công, kiểm tra từ một bản clone mới. Cộng tác viên nên lưu công việc riêng rồi clone lại hoặc chuyển các thay đổi cần thiết sang lịch sử mới.

Tham khảo [hướng dẫn git lfs migrate](https://github.com/git-lfs/git-lfs/blob/main/docs/man/git-lfs-migrate.adoc) và [cách kiểm tra nhánh đích khi push](https://git-scm.com/docs/git-push).
