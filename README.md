# Web tạo thẻ học viên Nguyễn Trình – Streamlit

## Deploy lên Streamlit Community Cloud
1. Giải nén ZIP.
2. Đưa toàn bộ file trong thư mục này vào thư mục gốc của GitHub repository.
3. Mở https://share.streamlit.io/ và đăng nhập bằng GitHub.
4. Chọn Create app, chọn repository, branch `main`, Main file path `app.py`.
5. Trong Advanced settings, chọn Python 3.12 (khuyến nghị), rồi Deploy.
6. Nếu app đã tạo bằng một phiên bản Python khác, muốn đổi Python version phải xóa app trên Streamlit Cloud và tạo lại app; chỉ commit `.python-version` không đổi được phiên bản Python.

## Đầu vào
- Excel `.xlsx` (ưu tiên sheet CE, có cột Họ và tên).
- Ảnh trong ZIP hoặc tải nhiều ảnh JPG/PNG/WEBP.
- Nếu ảnh đang ở RAR, giải nén trên máy tính và nén lại thành ZIP trước khi tải.

## Đầu ra
- PDF A4 và Word theo mẫu tham chiếu CE K16.
- Kích thước tham chiếu: 9,7 × 6,25 cm/thẻ; 2 cột × 4 hàng.
- In PDF bằng A4, Actual Size / 100%.

## Lưu ý
Kiểm tra ảnh ghép trước khi in. Phiên làm việc không phải kho lưu trữ hồ sơ lâu dài; tải file kết quả về máy.
