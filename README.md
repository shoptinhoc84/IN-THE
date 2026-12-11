# Web tạo thẻ học viên - Nguyễn Trình

## Chức năng
- Tải danh sách Excel `.xlsx`, đọc sheet `CE` và cột `Họ và tên`.
- Tải ảnh dạng ZIP/RAR hoặc nhiều ảnh JPG/PNG/WEBP.
- Ghép ảnh chính xác theo tên file hoặc theo `STT HỌ TÊN`; không tự ghép ảnh không rõ danh tính.
- Cho phép chọn lại ảnh thủ công cho từng học viên.
- Chỉnh tên trung tâm và dòng khóa/hạng hiển thị trên thẻ.
- Xuất PDF A4 và Word theo kích thước thẻ cố định tham chiếu mẫu CE K16: khoảng 9,7 x 6,25 cm.
- PDF bố trí 2 cột x 4 hàng, có khung viền từng thẻ làm đường cắt; không tự co giãn theo số lượng học viên.
- Khi in PDF chọn A4, tỷ lệ 100% / Actual size, tắt Fit / Shrink to page.
- Có thể bật mật khẩu truy cập bằng biến môi trường `APP_PASSWORD`.

## Định dạng tên ảnh khuyến nghị
- `NGUYỄN VĂN A.jpg`
- `1 NGUYỄN VĂN A.jpg` (số đầu là STT trong Excel)

Tên ảnh không trùng tên học viên sẽ được liệt kê để người vận hành ghép thủ công.

## Chạy thử trên máy tính
```bash
python -m venv .venv
# Windows: .venv\\Scripts\\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
python app.py
```
Mở `http://127.0.0.1:5000`.

## Triển khai Render
1. Giải nén dự án và đưa toàn bộ thư mục lên một GitHub repository.
2. Vào Render → New → Web Service → kết nối repository.
3. Render nhận cấu hình từ `render.yaml`; nếu tạo thủ công, Build Command: `pip install -r requirements.txt`, Start Command: `gunicorn --bind 0.0.0.0:$PORT app:app`.
4. Tạo biến môi trường `APP_PASSWORD` (mật khẩu riêng) và `SECRET_KEY` (chuỗi ngẫu nhiên dài).
5. Deploy và mở URL Render được cấp.

`apt.txt` cài `unar` để hỗ trợ giải nén RAR (bao gồm RAR5) và font DejaVu để in tiếng Việt trong PDF. Nếu gói build Render không cài được `unar`, tải ảnh dưới dạng ZIP thay thế.

## Lưu ý dữ liệu
- Bản mẫu hiện xử lý dữ liệu trong thư mục tạm của instance; không phải hệ thống lưu trữ hồ sơ lâu dài.
- Render Free có thể khởi động lại và xóa dữ liệu tạm. Hãy tải file kết quả về máy sau mỗi lần tạo.
- Không đưa CCCD, ngày sinh, số điện thoại lên thẻ; app chỉ sử dụng họ tên, ảnh và khóa/hạng theo mẫu thẻ tham khảo.
- Trước khi in, kiểm tra danh sách học viên và từng ảnh đã ghép. Ảnh thiếu sẽ không được thay bằng ảnh khác.


## Cắt thẻ theo mẫu CE K16
- Kích thước thẻ cố định trong bản cập nhật: rộng 9,7 cm x cao 6,25 cm (đo theo bố cục trang mẫu đã cung cấp).
- In PDF trên giấy A4 ở chế độ **Actual size / 100%**, không chọn Fit to page.
- In thử một trang và đo khung ngoài trước khi in số lượng lớn; máy in có thể có sai số cơ khí nhỏ.
