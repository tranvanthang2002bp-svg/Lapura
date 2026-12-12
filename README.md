# Phiếu tính giá căn hộ La Pura

Trang web: https://tranvanthang2002bp-svg.github.io/Lapura/

- `index.html` – trang web (đồng bộ giỏ hàng Google Sheet mỗi 60 giây, dựng ảnh PNG, xuất Excel).
- `templates.js` – bố cục, định dạng và công thức của 8 sheet PTG, tạo tự động từ file Excel.
- `tpl_lusso.xlsx`, `tpl_zr.xlsx` – file PTG (không macro) dùng cho nút Tải Excel.
- `tools/build_templates.py` – khi đổi file PTG: `python3 tools/build_templates.py <thư mục chứa PTG_Lusso.xlsm, PTG_Zenia_Risa.xlsm> .`
