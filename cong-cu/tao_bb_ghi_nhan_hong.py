#!/usr/bin/env python3
"""Biên bản ghi nhận tình trạng thiết bị hỏng không sửa được (1 trang). Thông tin khách thiếu thì để chấm điền tay.
JSON: khach{ten,dia_chi,dien_thoai,dai_dien,chuc_vu} (có thể rỗng), thiet_bi{ten,model,sl}, hu_hong[...], ket_luan, ten_tep.
Chạy: python3 cong-cu/tao_bb_ghi_nhan_hong.py don.json"""
import json, pathlib, sys
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
import tao_mau as m  # noqa: E402

TK = m.TK


def build(don, js):
    kh, tb = don.get("khach", {}), don["thiet_bi"]
    g = lambda k, n=40: kh.get(k) or m.dots(n)  # noqa: E731
    d = m.new_doc()
    d.styles["Normal"].font.size = m.Pt(12)
    m.quoc_hieu(d)
    m.title(d, "BIÊN BẢN GHI NHẬN TÌNH TRẠNG THIẾT BỊ", "(V/v: Máy bơm hỏng không sửa chữa được)")
    ng = don.get("ngay")   # [d, m, y]
    m.para(d, (f"Hôm nay, ngày {ng[0]:02d} tháng {ng[1]:02d} năm {ng[2]}" if ng else "Hôm nay, ngày ..... tháng ..... năm 2026") + f", tại {m.dots(60)}, chúng tôi gồm:", after=4)
    m.mixed(d, [("BÊN A (Bên sử dụng thiết bị): ", True), (g("ten", 50), True)])
    m.para(d, f"Địa chỉ: {g('dia_chi', 80)}", after=0)
    m.para(d, f"Điện thoại: {g('dien_thoai', 25)}", after=0)
    m.para(d, f"Đại diện: {g('dai_dien', 30)}          Chức vụ: {g('chuc_vu', 20)}", after=6)
    m.mixed(d, [("BÊN B (Đơn vị kiểm tra): ", True), (TK["ten"], True)])
    m.para(d, f"Địa chỉ: {TK['dia_chi']}", after=0)
    m.para(d, f"Mã số thuế: {TK['mst']}   Điện thoại: {TK['dien_thoai']}", after=0)
    m.para(d, f"Đại diện: {TK['dai_dien']['ho_ten']}          Chức vụ: {TK['dai_dien']['chuc_vu']}", after=6)
    m.para(d, "Hai bên cùng tiến hành kiểm tra và ghi nhận tình trạng thiết bị như sau:", after=4)
    m.para(d, "I. Thông tin thiết bị", bold=True, after=2, keep=True)
    m.table(d, ["STT", "Tên thiết bị", "Model", "SL", "Số seri"],
            [["1", tb["ten"], tb.get("model") or m.dots(15), str(tb.get("sl", "01")), m.dots(15)]],
            [1.2, 6.8, 3.3, 1.3, 3.4], size=12, center_cols=(0, 3))
    m.para(d, "II. Tình trạng hư hỏng ghi nhận được", bold=True, after=2, keep=True)
    for i, x in enumerate(don["hu_hong"], 1):
        m.para(d, f"{i}. {x}", after=1)
    m.para(d, "III. Kết luận", bold=True, after=2, keep=True)
    m.para(d, don["ket_luan"], after=2)
    m.para(d, f"Ý kiến khác: {m.dots(90)}", after=2)
    m.para(d, "Biên bản được lập thành 02 bản có giá trị như nhau, mỗi bên giữ 01 bản.", after=8)
    m.ANH_DAU = None
    m.sign_block(d, "ĐẠI DIỆN BÊN A", "ĐẠI DIỆN BÊN B", left_note="(Ký, ghi rõ họ tên)", gap=3)
    p = pathlib.Path(js).parent / (don.get("ten_tep", "BienBanGhiNhan") + ".docx")
    d.save(p)
    return p


if __name__ == "__main__":
    print(build(json.load(open(sys.argv[1], encoding="utf-8")), sys.argv[1]))
