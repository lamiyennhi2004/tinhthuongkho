# Tính thưởng bộ phận kho

Trang web tính thưởng kho chạy hoàn toàn trong trình duyệt: chọn 3 file Excel (Bảng kê hóa đơn, Chi tiết doanh thu - lợi nhuận, Báo cáo Shopee tổng hợp), nhập tháng, bấm **Tính thưởng**, rồi tải file Excel kết quả (sheet TÍNH THƯỞNG, DATA, SHOPEE, TIKTOK, MANHINH, Dự án&sỉ).

File dữ liệu **không được tải lên máy chủ nào**: mọi phép tính chạy ngay trên máy người dùng. Repo này chỉ chứa mã nguồn, không chứa dữ liệu bán hàng.

## Kết nối thư mục (Chrome hoặc Edge trên máy tính)

Bấm **Kết nối thư mục**, chọn thư mục chứa 3 file Excel. Trang tự nhận file theo tên (tên cần có chữ "Bang ke", "Chi tiet" hoặc "Shopee", có dấu hay không dấu đều được; nếu có nhiều file cùng loại thì lấy file mới sửa gần nhất), tính luôn và lưu file `TINH_THUONG_KHO_<tháng>.xlsx` vào chính thư mục đó. Lần sau mở trang, bấm **Dùng lại thư mục** là chạy tiếp, không cần chọn lại.

Tính năng này cần Chrome/Edge và trang phải mở từ GitHub Pages hoặc mở trực tiếp file `index.html` trên máy. Trình duyệt khác thì vẫn chọn từng file như bình thường.

## Đưa lên GitHub Pages

1. Tạo repo mới trên GitHub, tải toàn bộ các file trong thư mục này lên (giữ nguyên thư mục `vendor/`).
2. Vào **Settings → Pages**, phần *Build and deployment* chọn **Deploy from a branch**, branch `main`, thư mục `/ (root)`, bấm **Save**.
3. Sau 1-2 phút, link sẽ có dạng `https://<tên-tài-khoản>.github.io/<tên-repo>/`.

## Các file

- `index.html`: giao diện.
- `tinh-thuong.js`: quy tắc tính thưởng (giống script `tinh_thuong_kho.py`). Muốn thêm shop mới vào bảng tên hiển thị, sửa `SHOP_DISPLAY_MAP` ở đầu file.
- `vendor/`: thư viện đọc/ghi Excel (SheetJS 0.18.5, ExcelJS 4.4.0), để sẵn trong repo nên trang không phụ thuộc CDN.
