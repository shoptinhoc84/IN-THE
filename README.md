# Tạo thẻ học viên CE K16 – bám sát file gốc

## Bản này sửa theo file `CE K16(1).docx` người dùng cung cấp
- Khổ giấy Letter 21,59 × 27,94 cm, lề 1 cm.
- Mỗi thẻ 9,306 × 5,816 cm.
- Phần đầu thẻ cao 1,228 cm.
- Cột ảnh rộng 3,055 cm; cột nội dung 6,251 cm.
- 2 cột × 4 hàng mỗi trang.
- Ảnh được xoay đúng EXIF, nền trong suốt chuyển trắng, giữ tỷ lệ và đặt vừa khung; không kéo méo hoặc cắt mất đầu/vai.
- Xuất PDF nhúng DejaVu để hiển thị tiếng Việt.
- Xuất Word dùng Times New Roman và ngắt dòng thật; không in chuỗi `\\n`.
- Họ tên giữ nguyên từ Excel, chỉ chuyển chữ hoa để in trên thẻ.

## Cài đặt
`requirements.txt` và `packages.txt` đã được thiết lập. Streamlit Cloud chọn Python 3.12.

## Triển khai
Upload toàn bộ file trong ZIP vào thư mục gốc GitHub, ghi đè bản cũ; commit rồi reboot Streamlit.

## Dữ liệu
Tải Excel `.xlsx` và ảnh ZIP hoặc nhiều ảnh JPG/PNG/WEBP. Kiểm tra từng ảnh ghép trước khi xuất.
