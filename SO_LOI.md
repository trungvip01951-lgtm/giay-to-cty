# Sổ lỗi đã mắc
| Ngày | Lỗi | Đã xử lý |
|---|---|---|
| 23/10/2026 | Hồ sơ ghi "PDG số 2" (đúng: PGD) ở 4 chỗ | Sửa hết |
| 23/10/2026 | Phiếu xuất kho/bàn giao/bảo hành ghi người ký "Nguyễn Trung", đúng quy tắc là Hà Thu Thảo | Sửa hết (3 chỗ) |
| 23/10/2026 | Hợp đồng 3.5 thiếu ô Thành tiền; 3.1/3.5 ghi "Tòa án kinh tế"; 3.5 ghi sai tên Bộ luật Dân sự; 3.1 ghi địa danh cũ "TP Bắc Ninh" | Đã sửa (địa danh mới để chờ khách xác nhận) |
| 23/10/2026 | Tên ngân hàng ghi 3 kiểu khác nhau | Thống nhất một kiểu |
| 23/10/2026 | Mẫu 3.2/3.3 thiếu quốc hiệu, khác 3.6/3.9 | Thêm quốc hiệu |
| 23/10/2026 | 3.4: Phó Giám đốc bên B ký nhưng chưa ghi giấy ủy quyền | Thêm dòng "theo Giấy ủy quyền số... ngày..." |
| 28/10/2026 | Báo giá BG-28102026-006 (phần mềm báo giá) ghi "PDG số 2" thay vì "PGD số 2" | Chưa sửa (cần sửa trong phần mềm báo giá) |
| 10/12/2026 | Khối ký hợp đồng khách (HB) tách sang trang sau (chữ ký một trang, tên trang sau) | Sửa riêng; từ 16/12 lam.py tự giữ khối ký liền trang |
| 10/12/2026 | Script thay chữ lặp vô tận khi chữ mới chứa chữ cũ ("DN80" → "DN80 (nối mặt bích)") | Tìm tiếp từ sau chỗ vừa thay |
| 11/12/2026 | 3 phiếu tràn trang (mô tả hàng dài, bản có dấu chừa khoảng ký lớn) | lam.py tự co chữ / bớt khoảng ký, báo LỖI nếu vẫn tràn |
| 19/12/2026 | Bản in hợp đồng Môi Trường Hà Nam ghép từ bản _CoDau (có dấu) – anh cần bản KHÔNG dấu để in rồi ký tay | Bản in luôn lấy PDF không dấu (lam.py --in đã đúng); không ghép tay từ _CoDau |
