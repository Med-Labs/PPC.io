# Công cụ này do Dương Kim Thủy xây dựng và triển khai đối với nhà máy PPC

# Công cụ nhập tác nghiệp cắt – TNC Long An

Trang web tĩnh chạy trên GitHub Pages, cho phép:

- Chọn một trong 6 sheet của file mẫu.
- Nhập/copy dữ liệu sản lượng và PO.
- Dán nguyên khối Marker Report.
- Nhập tên sơ đồ, tỷ lệ size và số lớp cho vải chính, vải lót, vải phối, Keo 1, Keo 2 và Keo 3.
- Xuất lại file `.xlsx` giữ nguyên toàn bộ sheet, công thức, định dạng và biểu mẫu in.
- Ép Microsoft Excel tính lại toàn bộ công thức khi mở file tải xuống.
- Xử lý hoàn toàn trên trình duyệt; dữ liệu không được gửi lên máy chủ.


## Lưu ý vận hành

- Không đổi tên `template.xlsx` nếu không sửa hằng số `TEMPLATE_URL` trong `app.js`.
- Có thể dùng nút **Nạp file mẫu khác** để chạy với một workbook khác có cùng cấu trúc.
- Khi mở file kết quả bằng Microsoft Excel, công thức sẽ tự động tính lại. Không cần macro.
- Dữ liệu tạm chỉ được lưu trong Local Storage của trình duyệt khi bấm **Lưu tạm**.
