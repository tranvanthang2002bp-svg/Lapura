# Phiếu tính giá căn hộ La Pura

Trang web: https://tranvanthang2002bp-svg.github.io/Lapura/

## Cập nhật file PTG (làm được trên điện thoại)
1. Mở https://github.com/tranvanthang2002bp-svg/Lapura/tree/main/ptg
2. Bấm **Add file → Upload files**, chọn file Excel PTG mới (.xlsm hoặc .xlsx), bấm **Commit changes**.
3. Đợi khoảng 1 phút, tải lại trang web.

Quy tắc:
- Tên file có chữ **Lusso** → dùng cho phân khu Lusso. Tên file có chữ **Zenia** hoặc **Risa** → dùng cho Zenia & Risa.
- Nếu có nhiều file cùng phân khu, web dùng file được tải lên gần nhất. Tải lên file trùng tên thì file cũ được thay luôn.
- Web nhận sheet theo tên: Lusso cần sheet có chữ "VAY", "18 THÁNG", "50%", "70%"; Zenia & Risa cần sheet "VAY … VP", "VAY … MB", "18 THÁNG", "70%".
- Ô nhập liệu được nhận theo nhãn ở cột C (Khách hàng, Ngày cọc dự kiến, Đại lý, Mã căn hộ, Diện tích…, Tổng giá bán (chưa bao gồm chiết khấu…), …không nhận bảo lãnh, Ký Thỏa thuận đặt cọc). Giữ nguyên các nhãn này.
- Ảnh phiếu lấy đúng vùng in (Print Area) của sheet và bỏ các dòng/cột đang ẩn.

## Các file
- `index.html` – trang web (đồng bộ giỏ hàng Google Sheet mỗi 60 giây, dựng ảnh PNG, xuất Excel).
- `ptg.js` – đọc file PTG trong thư mục `ptg/` và dịch công thức Excel để tính.
- `ptg/` – file PTG đang dùng.
