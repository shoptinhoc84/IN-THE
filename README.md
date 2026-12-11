# Web tạo thẻ học viên Nguyễn Trình – Streamlit

## Bản sửa khung thẻ và font tiếng Việt
- PDF: nhúng font DejaVu Sans có tiếng Việt; có khung ngoài, đường kẻ ngang dưới tiêu đề, đường chia ảnh/nội dung.
- Word: thêm viền 4 cạnh cho từng thẻ; kẻ đường ngang dưới phần tiêu đề; kẻ đường dọc ngăn ảnh và nội dung.
- Font Word: khai báo đầy đủ ASCII, hAnsi, East Asia và Complex Script là Times New Roman.
- Danh sách chọn ảnh hiển thị tên file dễ nhận biết; giá trị lưu vẫn là đường dẫn ảnh, không thay đổi họ tên lấy từ Excel.
- Kích thước tham chiếu mẫu CE K16: 9,7 × 6,25 cm; bố cục 2 cột × 4 hàng.

## Deploy
1. Giải nén ZIP.
2. Upload toàn bộ nội dung thư mục vào thư mục gốc GitHub repository, ghi đè file cũ.
3. Mở https://share.streamlit.io/ → Create app.
4. Chọn repository, branch `main`, Main file path `app.py`.
5. Chọn Python 3.12 trong Advanced settings.
6. Deploy hoặc reboot ứng dụng.

## Đầu vào
- Excel `.xlsx`, ưu tiên sheet CE và cột Họ và tên.
- Ảnh ZIP hoặc nhiều ảnh JPG/PNG/WEBP. RAR cần giải nén thành ZIP trước khi tải.

## In
- In PDF trên giấy A4, chọn Actual Size / 100%, tắt Fit to page.
- In thử một trang và đo khung thẻ trước khi in hàng loạt.
