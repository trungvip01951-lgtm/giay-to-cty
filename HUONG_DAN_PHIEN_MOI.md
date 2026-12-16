# Hướng dẫn làm việc cho phiên mới (cập nhật 27/10/2026)
## Việc anh Trung hay nhờ và cách làm
> Từ 16/12/2026: hợp đồng, 3 phiếu, báo giá, đề nghị, nghiệm thu, biên bản hỏng, nhãn → dùng `cong-cu/lam.py` (xem TRANG_THAI.md). Bảng dưới là cách làm từng bước / văn bản của khách.
| Việc | Cách làm |
|---|---|
| Nhận đơn của khách (bước đầu tiên) | `python3 cong-cu/tra_khach.py <MST hoặc tên>` lấy thông tin từ du-lieu/khach_hang.json; khách có mẫu hợp đồng riêng (trường mau_hop_dong) thì làm theo mẫu đó. Thông tin mới thì cập nhật vào du-lieu/khach_hang.json |
| Đề nghị thanh toán (hợp đồng chia 2 lần, hoặc phần còn lại) | Lấy mẫu giay-to-khach-hang/FATA/ và cong-cu/tao_denghi_fata.py làm gốc: đổi số hợp đồng, ngày, số tiền; tiền tính bằng mã, đối chiếu bảng công nợ nếu anh gửi; chữ bằng hàm doc_so. Có dấu: `python3 cong-cu/tao_denghi_fata.py dau-chu-ky/dau_chu_ky_moi_ghep.png thu_muc_ra` |
| Mẫu giấy tờ Trung Kiên (thanh lý, nghiệm thu, ủy quyền, giới thiệu, phụ lục, đối chiếu công nợ, đơn đặt hàng, nhận hàng NK) | `python3 cong-cu/tao_mau.py` (không dấu, ra mau-giay-to/). Có dấu: `python3 cong-cu/tao_mau.py dau-chu-ky/dau_chu_ky_moi_ghep.png thu_muc_ra` |
| Hợp đồng/phụ lục của khách (Word) cần dấu | Đổi sang PDF: `soffice --headless --convert-to pdf --outdir ra file.docx`; rồi `python3 cong-cu/chen_dau_pdf.py vao.pdf ra.pdf dau-chu-ky/dau_chu_ky_moi_ghep.png dau-chu-ky/dau_tron_sach.png`. Công cụ tự tìm khối "ĐẠI DIỆN BÊN BÁN" ở trang cuối, chèn dấu giáp lai mọi trang. Không sửa nội dung hợp đồng của khách; chỉ báo nếu thấy lỗi (ví dụ "PDG" thay vì "PGD") |
| Bản trông như mới quét (làm cho MỌI bản có dấu) | `python3 cong-cu/lam_ban_scan.py ten_CoDau.pdf ten_Scan.pdf` (cần có PDF; Word thì đổi sang PDF trước). Kết quả là PDF dạng ảnh |
| Đề nghị thanh toán theo báo giá (100% hoặc tỷ lệ khác) | Tạo giay-to-khach-hang/<khach>/don_<số báo giá>.json (mẫu: giay-to-khach-hang/HoangVienQuangBa/don_BG-28102026-006.json) rồi `python3 cong-cu/tao_denghi_100.py don.json dau-chu-ky/dau_chu_ky_moi_ghep.png`; đổi sang PDF rồi làm bản Scan |
| Hợp đồng mua bán 100% + biên bản giao nhận cho đơn đã xuất hóa đơn | Tạo giay-to-khach-hang/<khach>/don_<hóa đơn>.json (mẫu: giay-to-khach-hang/TienDai/don_HD00002469.json, có kiểm tra tổng tiền khớp hóa đơn) rồi `python3 cong-cu/tao_hopdong_giaonhan.py don.json [anh_dau.png]`. Điều khoản chuẩn lấy từ mục 3.5 hồ sơ. Số và ngày hợp đồng để trống cho anh điền (không tự điền ngày lùi) |
| Bảng công nợ (Excel) | File làm việc của anh: cong-no/CongNo_TrungKien.xlsx (6 sheet: TongHop, DonHang, ChiTiet, ThuTien, KhachHang, HuongDan). Anh nhập dữ liệu thật vào file này; KHÔNG chạy lại cong-cu/tao_bang_cong_no.py đè lên (script chỉ để tạo mẫu ban đầu). Nhờ cập nhật: đọc file anh gửi, sửa bằng openpyxl, giữ công thức |
| Công nợ riêng một khách (mỗi đơn một sheet, có macro) | cong-no/CongNo_ThuLien.xlsm. Nút TẠO ĐƠN MỚI chép MAU_DON, đặt tên ĐH-dd.mm.yy, tự thêm TongQuan (macro cong-cu/vba/Module1.bas, đóng gói bằng cong-cu/vba/tao_vba_bin.py qua LibreOffice). Bảng giá ở sheet BangGia (anh tự thêm dòng). Khách khác: sửa KHACH, BANG_GIA trong cong-cu/tao_cong_no_mot_khach.py, chạy với tên tệp ra mới. Kiểm thử bằng LibreOffice UNO (chạy macro, đọc ô). Không chạy lại đè file anh đang dùng |
| Hợp đồng do mình soạn (mẫu chuẩn 3.5) có dấu + giáp lai + scan | JSON như giay-to-khach-hang/SaoDo/hopdong_2RP25-160-2.2.json (thiếu thông tin bên A thì bỏ trống, tự ra chấm chấm). `python3 cong-cu/tao_hopdong_giaonhan.py don.json dau-chu-ky/dau_chu_ky_moi_ghep.png` → đổi _CoDau.docx sang PDF → `chen_dau_pdf.py ... 40 "-"` (chỉ giáp lai) → `lam_ban_scan.py` |
| Đơn đặt hàng theo mẫu của khách | `python3 cong-cu/dien_don_dat_hang_khach.py don.json` (mẫu: giay-to-khach-hang/VLINE/don_290926.json), đổi PDF, `chen_dau_pdf.py ... 40 "ĐẠI DIỆN BÊN B"`, rồi scan |
| Ký đóng dấu PDF đã in sẵn tên Giám đốc (bộ phiếu xuất kho/bảo hành/bàn giao từ phần mềm báo giá) | `python3 cong-cu/ky_dong_dau_tren_ten.py vao.pdf ra_CoDau.pdf dau-chu-ky/dau_tron_chu_ky_khong_ten.png` rồi `lam_ban_scan.py`. Không giáp lai nếu là các phiếu riêng |
| Bộ 3 phiếu (xuất kho, bảo hành, bàn giao) bản Word in, theo hóa đơn | JSON như giay-to-khach-hang/KFFan/bo3phieu_HD2640.json (có kiểm tổng khớp hóa đơn) rồi `python3 cong-cu/tao_bo3phieu.py don.json`. Bản có dấu: thêm "gap_ky": 6, "gap_ky_bh": 6 vào JSON, tạo lại, đổi PDF, `ky_dong_dau_tren_ten.py vao.pdf ra_CoDau.pdf dau-chu-ky/dau_tron_chu_ky_khong_ten.png 40 "Nguyễn Trung"`, rồi lam_ban_scan.py |
| Nhãn gửi hàng dán kiện (PDF) | Thêm khóa "nhan" {ten_hang, so_kien, ghi_chu} vào JSON bộ 3 phiếu rồi `python3 cong-cu/tao_nhan_gui_hang.py don.json ra.pdf` |
| Báo giá (bảng chào giá) Word + PDF | JSON như giay-to-khach-hang/BaoGia/bg_14112026_50GDL18-15x9.json rồi `python3 cong-cu/tao_bao_gia.py bg.json`, đổi PDF; kiểm 1 trang |
| Hợp đồng thanh toán 2 lần (vd 70/30) + nghiệm thu + đề nghị TT từng lần | Mẫu giay-to-khach-hang/Watech/: hopdong_*.json ("thanh_toan": "2_lan", "lan1_phan_tram") → tao_hopdong_giaonhan.py và tao_nghiem_thu.py; denghi_lan*.json ("ngay_lap": null để trống ngày) → tao_denghi_100.py |
| Văn bản Word chưa căn chỉnh (mẫu khách gửi) | Sửa nội dung xong chạy `python3 cong-cu/can_chinh_docx.py file.docx`, đổi PDF xem lại; thông tin bên A/B nên đưa về cùng kiểu bảng cho thẳng hàng (QUY_TAC 02/12/2026) |
| Ảnh dấu/chữ ký mới | `python3 cong-cu/tach_nen_muc.py anh.jpg ra.png do|xanh [tam_x,tam_y,ban_kinh]` |
## Thông số đã chốt
- A4, lề trên/dưới 20 mm, trái 30 mm, phải 20 mm (NĐ 30/2020/NĐ-CP, Phụ lục I). Times New Roman 12.
- Dấu tròn 40 mm (giả định: anh chưa đo dấu thật; đo ra khác thì sửa SEAL_CM trong cong-cu/tao_mau.py và tham số mm của chen_dau_pdf.py). Chữ ký rộng khoảng 1,7 lần dấu như ảnh gốc.
- Khối ký: hai cột bằng nhau, tiêu đề căn giữa cột. Giáp lai: dấu chia thành n lát bằng nhau (n = số trang), mỗi trang một lát sát mép phải, giữa trang.
- Điện thoại in giấy tờ 096.432.9898; không in email, website. Ngân hàng ghi một cách theo QUY_TAC.md.
- Ngày lập giấy: ngày làm, nếu anh không nói khác.
## Cài đặt môi trường
`pip install -r requirements.txt`; cần libreoffice và poppler-utils. Kiểm tra bố cục: xuất PDF, xem từng trang bằng pdftoppm; giấy nhỏ cố gắng gọn 1 trang.
## Chưa có / cần anh bổ sung khi dùng đến
Số CCCD, ngày cấp, nơi cấp của anh (không lưu trong kho); đường kính dấu thật; mã ngành kinh doanh; bộ mẫu Thịnh Vượng (làm khi anh bảo, theo mục 1.2 hồ sơ). Giấy phép đăng ký kinh doanh gốc (PDF) không lưu trong kho vì có số CCCD; thông tin đã có trong du-lieu/.
