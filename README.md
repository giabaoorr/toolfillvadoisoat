# Tool Auto Fill & Đối Soát Hồ Sơ PDF

Ứng dụng desktop Windows hỗ trợ tự động điền dữ liệu, gán liên kết file PDF tổng, quy đổi số trang theo khổ giấy và đối soát mẫu Excel metadata **cấp Hồ sơ**.

## Tính năng chính

1. **Tab `Auto fill Hồ sơ`**:
   - Chọn hoặc kéo-thả file Excel mẫu hồ sơ (`.xlsx`, `.xlsm`), thư mục chứa file PDF tổng (quét cả thư mục con) và file Excel metadata chi tiết (tùy chọn).
   - Tự động gán hyperlink **file PDF tổng** (`<Mã hồ sơ>.pdf`) vào cột `S – File PDF` (tự chèn cột sau `Ghi chú` nếu chưa có).
   - Tự động đếm và quy đổi số trang PDF tổng về chuẩn **A4** vào cột `K – Số lượng trang`:
     - Nhỏ hơn `0.90 × A4` (gồm nhỏ hơn A5, đúng A5, và giữa A5–A4): `2 tờ = 1 A4` (`0.5 A4`, lẻ làm tròn lên).
     - `0.90` – `1.45 × A4`: `1 A4`.
     - `1.45` – `2.85 × A4` (A3): `1 A3 = 2 A4`.
   - Tự động đếm cột `I – Tổng số tài liệu trong hồ sơ` từ file Excel meta chi tiết (`<Mã hồ sơ>.0000001` → `.000000n`).
   - Điền hàng loạt giá trị danh mục chuẩn CSDL (`C` Thời hạn lưu trữ `01..07`, `D` Chế độ sử dụng `01..03`, `E` Ngôn ngữ chọn nhiều `01..11` nối bằng `, `, `L` Tình trạng vật lý `01..03`, `N` Mức độ tin cậy `01..03`, `P` Chế độ dự phòng `1/0`, `Q` Tình trạng dự phòng `01/02`).
   - Hộp thoại thông báo hoàn thành kèm danh sách chi tiết lỗi và nút chuyển thẳng sang tab **Đối soát & Sửa**.

2. **Tab `Đối soát & Sửa`**:
   - Bố cục 3 khung: Danh sách hồ sơ | Xem trước PDF tổng (lazy render, zoom, bôi đen & copy chữ OCR) | Form chỉnh sửa trực tiếp 19 cột.
   - Tự động sửa link hỏng khi đổi ổ đĩa/thư mục, chuẩn hóa định dạng ngày `DD/MM/YYYY`, kiểm tra danh mục CSDL, ràng buộc `P = 1` bắt buộc nhập `Q`, đối chiếu số trang quy đổi A4, phát hiện file PDF tổng mồ côi / trùng tên.
   - Báo cáo chi tiết lỗi theo từng dòng / từng file (có thể sao chép) và khung cảnh báo lỗi ngay trên form sửa.

3. **Tab `Xem Excel`**:
   - Xem trực tiếp file Excel đang chỉnh sửa (chưa lưu) từ tab Auto fill / Đối soát hoặc mở file độc lập (`read_only=True`).
   - Phân trang (mặc định 100 dòng/trang), tìm kiếm tức thì, lọc dòng trống theo cột, cuộn ngang bằng `Shift + lăn chuột`.

4. **Tab `Cấu hình`**:
   - Chọn các cột cần kiểm tra ô trống cho tab Đối soát (lưu vào `settings.json`).

## Cài đặt & chạy

Yêu cầu Python 3.11+ trên Windows:

```cmd
pip install -r requirements.txt
py main.py
```

Hoặc nhấp đúp `Chay_HoSoTool.bat`.

## Chạy kiểm thử

```cmd
py -m pytest -v
```
