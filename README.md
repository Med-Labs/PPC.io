# Công cụ nhập tác nghiệp cắt – TNC Long An

Trang web tĩnh chạy trên GitHub Pages, cho phép:

- Chọn một trong 6 sheet của file mẫu.
- Nhập/copy dữ liệu sản lượng và PO.
- Dán nguyên khối Marker Report.
- Nhập tên sơ đồ, tỷ lệ size và số lớp cho vải chính, vải lót, vải phối, Keo 1, Keo 2 và Keo 3.
- Xuất lại file `.xlsx` giữ nguyên toàn bộ sheet, công thức, định dạng và biểu mẫu in.
- Ép Microsoft Excel tính lại toàn bộ công thức khi mở file tải xuống.
- Xử lý hoàn toàn trên trình duyệt; dữ liệu không được gửi lên máy chủ.

## Các file cần đưa lên GitHub

Giữ nguyên cấu trúc:

```text
index.html
style.css
app.js
template.xlsx
.nojekyll
vendor/
  jszip.min.js
```

## Đưa lên GitHub Pages

1. Tạo repository mới trên GitHub.
2. Upload toàn bộ các file/thư mục ở trên vào nhánh `main`.
3. Vào **Settings → Pages**.
4. Tại **Build and deployment**, chọn **Deploy from a branch**.
5. Chọn nhánh **main**, thư mục **/(root)**, sau đó bấm **Save**.
6. Chờ GitHub cung cấp địa chỉ dạng `https://ten-tai-khoan.github.io/ten-repository/`.

## Lưu ý vận hành

- Không đổi tên `template.xlsx` nếu không sửa hằng số `TEMPLATE_URL` trong `app.js`.
- Có thể dùng nút **Nạp file mẫu khác** để chạy với một workbook khác có cùng cấu trúc.
- Khi mở file kết quả bằng Microsoft Excel, công thức sẽ tự động tính lại. Không cần macro.
- Dữ liệu tạm chỉ được lưu trong Local Storage của trình duyệt khi bấm **Lưu tạm**.
