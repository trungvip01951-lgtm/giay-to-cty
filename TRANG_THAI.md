# Trạng thái (đọc đầu phiên – giữ dưới 3 KB; cập nhật cuối mỗi lượt làm)
Cập nhật: 18/12/2026

## Làm nhanh (1 lệnh = Word + PDF + tự kiểm + dấu + Scan + bản in + nhật ký)
- Tra khách: `python3 cong-cu/tra_khach.py <MST|tên>`; kiểm danh bạ: `python3 cong-cu/kiem_danh_ba.py`
- `python3 cong-cu/lam.py <hd|3phieu|baogia|denghi|nghiemthu|bbhong|nhan> giay-to-khach-hang/<Khach>/<don>.json [--scan] [--in [N]] [--nk "nhật ký"]`
  JSON mẫu: hd → Pentair/hopdong.json; 3phieu → AChien/bo3phieu_11122026.json (nhãn: thêm "nhan" như TrungThaoSang/bo3phieu_10122026.json); baogia → BaoGia/bg_06122026_80LHS80-20-7.5.json; denghi → KhangAn/denghi.json; bbhong → BienBanGhiNhan/bom_gieng_30kw.json.
  Báo LỖI thì sửa JSON rồi chạy lại; chỉ gửi khi "KẾT QUẢ: ĐẠT HẾT". Văn bản của khách (Word khách gửi): xem HUONG_DAN_PHIEN_MOI.md.
- Bản có dấu/bản in không lưu lên kho (.gitignore) – chạy lại lam.py để có lại. Bản _Scan và Word/JSON/PDF gốc vẫn lưu.
- Trả file: tải bản _Scan.pdf + .docx lên Drive thư mục "Giấy tờ công ty" (id 1ke3VpGXrH7JzmCExW_lz6JEbEd-xfO5n, công cụ Google Drive create_file, base64Content dạng sha256:<hash>:<đường dẫn>) rồi gửi link về kênh giấy-tờ-công-ty.
- Nhật ký: nhat-ky/<năm-tháng>.md (lam.py --nk tự ghi). Chỉ mở khi cần tra việc cũ.

## Đang chờ anh Trung trả lời
1. Khang An bản 09/12 (HĐ 0912/HĐKT): STK bên B 1100001345555 MB Bank có phải của Trung Kiên? Tiêu đề còn "HỢP ĐỒNG KINH TẾ".
2. Khang An HĐ 0412 (đã gửi 09/12) còn câu "tiền mặt hoặc chuyển khoản" – có làm lại không.
3. Bách Khoa: chưa có MST; hóa đơn nháp 12/12 đang tên 3M.
4. HB (Hòa Bình) 0312/0313: chờ khách chốt rồi đóng dấu + Scan; thông số "Cột áp 5 m" máy thổi khí RL80-11KW.
5. Danh bạ: tên công ty mã QuatSo5KW (MST 0108169065); MST Xcelwood, Trần Dũng.
6. Thiếu SĐT: Long Thịnh; nhà xe chành Mạnh Dũng 36 (Trung Thảo Sang); loại bơm A Hoàng 100WB70-15-5.5.
7. Biên bản ghi nhận bơm giếng 30 kW (06/03/2026): thông tin bên A, model, số seri.
8. Tan R bản khách chốt vẫn tên "HỢP ĐỒNG KINH TẾ".
9. Vit Garment: bản Scan có dấu chưa tải lên Drive (bị chặn quyền 16/12) – chờ anh cho phép.
10. Phú Sỹ: anh chỉ cần xuất kho; HĐ 0812/PS và bộ 3 phiếu 08/12 đã lên Drive không dùng – anh tự xoá trên Drive nếu muốn.
