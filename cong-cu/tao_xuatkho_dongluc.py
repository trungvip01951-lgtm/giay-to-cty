#!/usr/bin/env python3
"""Phiếu xuất kho bản nháp của nhà cung cấp Động Lực xuất bán cho Trung Kiên (theo mẫu Động Lực 24/06/2025),
không đơn giá, không chữ ký/dấu (Động Lực tự ký đóng dấu).
Chạy: python3 cong-cu/tao_xuatkho_dongluc.py don.json   (don: ngay [d,m,y], hang [{ten, dvt, sl}], ten_tep)"""
import json, pathlib, sys
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
import tao_mau as m  # noqa: E402

ROOT = pathlib.Path(__file__).resolve().parent.parent


def build(don, js):
    db = json.load(open(ROOT / "du-lieu/khach_hang.json", encoding="utf-8"))
    dl = [x for x in db["nha_cung_cap"] if x["ma"] == "DongLuc"][0]
    TK = m.TK
    d = m.new_doc()
    m.para(d, dl["ten"], bold=True, align=m.L, after=0, size=13)
    m.para(d, dl["dia_chi"], align=m.L, after=0)
    m.para(d, f"Mã số thuế: {dl['mst']}", align=m.L, after=10)
    m.para(d, "PHIẾU XUẤT KHO", bold=True, align=m.C, size=15, after=8)
    m.para(d, f"Người nhận hàng: {TK['ten']}", after=2)
    m.para(d, f"Địa chỉ: {TK['dia_chi']}", after=2)
    m.mixed(d, [("Nội dung: ", False), ("Xuất bán", True)], after=6)
    hang = don["hang"]
    rows = [[str(i), h["ten"], h["dvt"], str(h["sl"]), "", ""] for i, h in enumerate(hang, 1)]
    rows += [[str(len(hang) + 1), "", "", "", "", ""], ["", "Tổng", "", str(sum(h["sl"] for h in hang)), "", ""]]
    t = m.table(d, ["STT", "Tên vật tư", "Đơn vị tính", "Số lượng", "Đơn giá", "Thành tiền"], rows,
                [1.3, 7.2, 1.9, 1.8, 1.9, 1.9], center_cols=(0, 2, 3))
    for c in t.rows[-1].cells:
        for r in c.paragraphs[0].runs:
            r.bold = True
    t.rows[-1].cells[1].paragraphs[0].alignment = m.C
    n = don["ngay"]
    m.para(d, f"Hà Nội, ngày {n[0]:02d} tháng {n[1]:02d} năm {n[2]}", italic=True, align=m.R, after=6)
    s = d.add_table(rows=1, cols=3); s.autofit = False; m.shade_borders(s, borders=False)
    for i, x in enumerate(["Thủ trưởng đơn vị", "Người nhận hàng", "Thủ kho"]):
        q = s.rows[0].cells[i].paragraphs[0]; q.alignment = m.C; m.run(q, x, bold=True)
        q2 = s.rows[0].cells[i].add_paragraph(); q2.alignment = m.C; m.run(q2, "(Ký, ghi rõ họ tên)", italic=True)
    m.fix_layout(s, [5.4, 5.4, 5.4])
    p = pathlib.Path(js).parent / (don["ten_tep"] + ".docx")
    d.save(p)
    return p


if __name__ == "__main__":
    print(build(json.load(open(sys.argv[1], encoding="utf-8")), sys.argv[1]))
