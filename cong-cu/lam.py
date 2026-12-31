#!/usr/bin/env python3
"""MỘT LỆNH làm trọn bộ giấy tờ từ JSON đơn: tạo Word → hoàn thiện trình bày → PDF → TỰ KIỂM → (dấu) → (Scan) → (bản in) → (nhật ký).

Chạy:  python3 cong-cu/lam.py <loai> <don.json> [--dau] [--scan] [--in N] [--nk "nội dung nhật ký"]
  loai: hd (hợp đồng mua bán) | 3phieu (xuất kho + bảo hành + bàn giao) | baogia | denghi (đề nghị thanh toán)
        | nghiemthu | bbhong (biên bản ghi nhận hỏng) | nhan (nhãn gửi hàng)
  --dau   bản có dấu (_CoDau.pdf): hd/baogia/bbhong chèn dấu khối bên bán (hd thêm giáp lai); 3phieu ký đóng dấu trên tên Nguyễn Trung;
          denghi dùng bản _CoDau của công cụ.
  --scan  bản trông như quét từ bản có dấu (_Scan.pdf) - tự bật --dau.
  --in N  file in gộp: hd N bản (mặc định 2); 3phieu: xuất kho + bảo hành + bàn giao 2 bản (+ nhãn nếu JSON có "nhan").
  --nk    ghi 1 dòng vào nhat-ky/<năm-tháng>.md (ngày hôm nay).
Tự kiểm (ĐẠT/LỖI): số trang, tiêu đề từng trang (3 phiếu), tổng tiền và bằng chữ khớp kiem_tra_hoa_don, chữ cấm
("kinh tế", "tiền mặt", "PDG"), khối ký nằm trọn trang cuối, chữ bị gãy trong ô bảng. 3 phiếu tràn trang thì tự thử co chữ 11 + bảo hành gọn.
Mã thoát 1 nếu có LỖI."""
import datetime, json, pathlib, re, subprocess, sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
CC = ROOT / "cong-cu"
DAU_GHEP, DAU_SACH = ROOT / "dau-chu-ky/dau_chu_ky_moi_ghep.png", ROOT / "dau-chu-ky/dau_tron_sach.png"
DAU_TREN_TEN = ROOT / "dau-chu-ky/dau_tron_chu_ky_khong_ten.png"
LO = "-env:UserInstallation=file:///tmp/claude-0/lo_render"
sys.path.insert(0, str(CC))
from tao_denghi_fata import doc_so  # noqa: E402

CONG_CU = {"hd": "tao_hopdong_giaonhan.py", "3phieu": "tao_bo3phieu.py", "baogia": "tao_bao_gia.py",
           "denghi": "tao_denghi_100.py", "nghiemthu": "tao_nghiem_thu.py", "bbhong": "tao_bb_ghi_nhan_hong.py"}
KHOI_KY = {"hd": "ĐẠI DIỆN BÊN BÁN", "baogia": "ĐẠI DIỆN BÊN BÁN", "bbhong": "ĐẠI DIỆN BÊN B", "nghiemthu": "ĐẠI DIỆN BÊN BÁN"}
TIEU_DE_3P = ["PHIẾU XUẤT KHO", "PHIẾU BẢO HÀNH", "BIÊN BẢN BÀN GIAO"]
CHU_CAM = [(r"kinh\s+tế", "chữ 'kinh tế' (phải là Hợp đồng mua bán)"), (r"tiền\s+mặt", "chữ 'tiền mặt' (chỉ chuyển khoản)"),
           (r"\bPDG\b", "'PDG' (phải là PGD)")]
GAY = [r"Chiế\s+c\b", r"\bST\s*\n\s*T\b", r"Thàn\s+h\b", r"Đơ\s+n\b"]   # chữ bị gãy trong ô hẹp

loi, bao = [], []


def chay(cmd, **kw):
    r = subprocess.run([str(c) for c in cmd], capture_output=True, text=True, **kw)
    if r.returncode:
        sys.exit(f"LỖI khi chạy {' '.join(map(str, cmd))}:\n{r.stdout}\n{r.stderr}")
    return r.stdout


def pdf(docx):
    chay(["soffice", LO, "--headless", "--convert-to", "pdf", "--outdir", docx.parent, docx], timeout=180)
    return docx.with_suffix(".pdf")


def chu(p, f=None, l=None, layout=False):
    a = ["pdftotext"] + (["-layout"] if layout else []) + (["-f", f, "-l", l] if f else []) + [p, "-"]
    return chay(a)


def so_trang(p):
    return int(re.search(r"Pages:\s+(\d+)", chay(["pdfinfo", p])).group(1))


def kiem(dk, ten):
    (bao if dk else loi).append(("ĐẠT " if dk else "LỖI ") + ten)
    return dk


def hoan_thien(docx):
    """Đồng bộ trình bày: dòng tiêu đề bảng lặp lại khi sang trang; bảng khối ký không tách trang và đi liền đoạn ngay trước."""
    import docx as dx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    d = dx.Document(docx)
    for t in d.tables:
        if len(t.rows) > 1:
            trpr = t.rows[0]._tr.get_or_add_trPr()
            if trpr.find(qn("w:tblHeader")) is None:
                trpr.append(OxmlElement("w:tblHeader"))
    body = list(d.element.body.iterchildren())
    for t in d.tables:
        x = "".join(c.text for c in t.rows[0].cells).upper()
        if "ĐẠI DIỆN" not in x or len(t.rows) > 4:
            continue
        for r in t.rows:
            trpr = r._tr.get_or_add_trPr()
            if trpr.find(qn("w:cantSplit")) is None:
                trpr.append(OxmlElement("w:cantSplit"))
            for c in r.cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = r is not t.rows[-1]
        i = body.index(t._tbl)
        if i and body[i - 1].tag == qn("w:p"):
            dx.text.paragraph.Paragraph(body[i - 1], d).paragraph_format.keep_with_next = True
    d.save(docx)


def tao(loai, don, js, them=None):
    """Chạy công cụ tạo Word; them = khóa ghi đè tạm (không đổi JSON gốc)."""
    src = js
    if them:
        src = js.parent / ".lam_tam.json"
        json.dump({**don, **them}, open(src, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    try:
        out = chay([sys.executable, CC / CONG_CU[loai], src] + ([DAU_GHEP] if loai == "denghi" and them and them.get("_dau") else []))
    finally:
        if them:
            src.unlink(missing_ok=True)
    ds = [js.parent / pathlib.Path(x).name for x in re.findall(r"([^\s'(\"]+\.docx)", out)]
    if not ds:
        sys.exit("LỖI: công cụ không báo tệp Word tạo ra:\n" + out)
    return ds


def kiem_noi_dung(loai, p, don):
    t, n = chu(p), so_trang(p)
    tl = t.lower()
    if loai == "3phieu":
        can = 1 if don.get("chi_xuat_kho") or don.get("chi_ban_giao") else 3
        kiem(n == can, f"số trang {n} (cần {can}, mỗi phiếu 1 trang)")
        for i in range(1, min(n, can) + 1):
            td = TIEU_DE_3P[2 if don.get("chi_ban_giao") else i - 1]
            kiem(td in chu(p, i, i), f"trang {i} là {td}")
            kiem("Nguyễn Trung" in chu(p, i, i), f"trang {i} có tên Nguyễn Trung ở chỗ ký")
    elif loai in ("baogia", "denghi", "bbhong", "nghiemthu"):
        kiem(n == 1, f"số trang {n} (cần 1)")
    if loai in KHOI_KY and n:
        cuoi = chu(p, n, n)
        kiem(KHOI_KY[loai] in cuoi, f"khối ký '{KHOI_KY[loai]}' ở trang cuối")
    kt = don.get("kiem_tra_hoa_don")
    if don.get("chi_ban_giao"):
        kt = None   # biên bản bàn giao không ghi tiền; tổng đã đối chiếu khi tạo Word
    if kt and loai in ("hd", "3phieu", "baogia"):
        so = f"{kt['tong']:,}".replace(",", ".")
        kiem(so in t, f"tổng cộng {so} có trong văn bản")
        if not (loai == "3phieu" and don.get("khong_gia")):
            bc = re.sub(r"[,\s]+", " ", doc_so(kt["tong"])).lower()
            kiem(bc in re.sub(r"[,\s]+", " ", tl), f"bằng chữ '{doc_so(kt['tong'])}'")
    elif loai in ("hd", "3phieu", "baogia"):
        bao.append("BỎ QUA kiểm tổng: JSON không có kiem_tra_hoa_don")
    for mau, ten in CHU_CAM:
        kiem(not re.search(mau, t, re.I if "PDG" not in mau else 0), f"không có {ten}")
    kiem(not any(re.search(g, t) for g in GAY), "không có chữ gãy dòng trong ô bảng (Chiếc, STT, Thành, Đơn)")
    return n


def main():
    a = sys.argv[1:]
    if len(a) < 2 or a[0] not in CONG_CU and a[0] != "nhan":
        sys.exit(__doc__)
    loai, js = a[0], pathlib.Path(a[1]).resolve()
    co = lambda k: k in a  # noqa: E731
    scan = co("--scan")
    dau = co("--dau") or scan
    i = a.index("--in") if co("--in") else -1
    so_in = int(a[i + 1]) if i >= 0 and i + 1 < len(a) and a[i + 1].isdigit() else (2 if i >= 0 else 0)
    nk = a[a.index("--nk") + 1] if co("--nk") else None
    don = json.load(open(js, encoding="utf-8"))
    ra = []

    if loai == "nhan":
        p = js.parent / ((don.get("ten_tep") or "Don") + "_NhanGuiHang.pdf")
        chay([sys.executable, CC / "tao_nhan_gui_hang.py", js, p]); ra.append(p)
    else:
        them = {"gap_ky": 6, "gap_ky_bh": 6} if (dau and loai == "3phieu") else {}
        docx = tao(loai, don, js, them or None)[0]
        if loai not in ("3phieu",):
            hoan_thien(docx)
        p = pdf(docx)
        if loai == "3phieu" and so_trang(p) > (1 if don.get("chi_xuat_kho") or don.get("chi_ban_giao") else 3) and not (don.get("co_chu_xk") and don.get("bh_gon")):
            bao.append("TỰ CHỈNH: 3 phiếu tràn trang → co chữ bảng xuất kho 11 + bảo hành gọn (đã ghi vào JSON)")
            don.update(co_chu_xk=11, bh_gon=True)
            json.dump(don, open(js, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
            docx = tao(loai, don, js, them or None)[0]; p = pdf(docx)
        can = 1 if don.get("chi_xuat_kho") or don.get("chi_ban_giao") else 3
        while loai == "3phieu" and them and so_trang(p) > can and them["gap_ky"] > 3:   # bản có dấu tràn: bớt khoảng ký
            them = {"gap_ky": them["gap_ky"] - 1, "gap_ky_bh": them["gap_ky_bh"] - 1}
            bao.append(f"TỰ CHỈNH: khoảng chừa dấu còn {them['gap_ky']} dòng cho vừa trang")
            docx = tao(loai, don, js, them)[0]; p = pdf(docx)
        n = kiem_noi_dung(loai, p, don)
        ra += [docx, p]
        if loai == "3phieu" and loi and any("số trang" in x for x in loi):
            loi.append("GỢI Ý: rút tên hàng còn 2 dòng (tên + hãng + model; thông số cùng 1 dòng)")

        if dau and loi:
            loi.append("CHƯA LÀM bản có dấu/Scan/bản in vì còn LỖI ở trên")
        elif dau:
            cd = p.with_name(p.stem + "_CoDau.pdf")
            if loai == "hd":
                chay([sys.executable, CC / "chen_dau_pdf.py", p, cd, DAU_GHEP, DAU_SACH, 40, KHOI_KY[loai]])
            elif loai in ("baogia", "bbhong", "nghiemthu"):
                chay([sys.executable, CC / "chen_dau_pdf.py", p, cd, DAU_GHEP, DAU_SACH, 40, KHOI_KY[loai]])
            elif loai == "3phieu":
                chay([sys.executable, CC / "ky_dong_dau_tren_ten.py", p, cd, DAU_TREN_TEN, 40, "Nguyễn Trung"])
            elif loai == "denghi":
                cdx = [x for x in tao(loai, don, js, {"_dau": 1}) if "CoDau" in x.name][0]
                cd = pdf(cdx)
            kiem(so_trang(cd) == n, f"bản có dấu giữ nguyên {n} trang")
            ra.append(cd)
            if scan:
                sc = cd.with_name(cd.name.replace("_CoDau", "_Scan"))
                chay([sys.executable, CC / "lam_ban_scan.py", cd, sc]); ra.append(sc)

        if so_in and not loi:
            tmp = js.parent / ".lam_trang"
            tmp.mkdir(exist_ok=True)
            if loai == "3phieu":
                chay(["pdfseparate", p, tmp / "t%d.pdf"])
                trang = [tmp / "t1.pdf"] * (2 if don.get("chi_ban_giao") else 1) + ([tmp / "t2.pdf", tmp / "t3.pdf", tmp / "t3.pdf"] if n >= 3 else [])
                if don.get("nhan"):
                    nh = js.parent / (don["ten_tep"] + "_NhanGuiHang.pdf")
                    chay([sys.executable, CC / "tao_nhan_gui_hang.py", js, nh]); trang.append(nh); ra.append(nh)
            else:
                trang = [p] * (so_in or 2)
            bi = p.with_name(f"BanIn_{p.stem}" + (f"_x{so_in}" if loai != "3phieu" else "") + ".pdf")
            chay(["pdfunite", *trang, bi]); ra.append(bi)
            for x in tmp.iterdir():
                x.unlink()
            tmp.rmdir()

    if nk:
        hn = datetime.date.today()
        f = ROOT / "nhat-ky" / f"{hn:%Y-%m}.md"
        if not f.exists():
            f.write_text(f"# Nhật ký {hn:%m/%Y}\n", encoding="utf-8")
        with open(f, "a", encoding="utf-8") as g:
            g.write(f"- {hn:%d/%m/%Y}: {nk}\n")
        bao.append(f"GHI nhật ký → {f.relative_to(ROOT)}")

    print("\n".join(bao + loi))
    print("TỆP:\n" + "\n".join((str(x.relative_to(ROOT)) if x.is_relative_to(ROOT) else str(x)) for x in ra))
    print("KẾT QUẢ:", "LỖI" if loi else "ĐẠT HẾT")
    sys.exit(1 if loi else 0)


if __name__ == "__main__":
    main()
