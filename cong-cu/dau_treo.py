#!/usr/bin/env python3
"""Đóng DẤU TREO: dấu tròn 40 mm ở góc trên bên trái trang 1, trùm lên phần đầu tên công ty (không chữ ký, không giáp lai).
Chạy: python3 cong-cu/dau_treo.py vao.pdf ra_DauTreo.pdf [mm=40]   rồi làm bản quét bằng lam_ban_scan.py
Chỉ dùng cho giấy tờ của Trung Kiên (tìm tên công ty ở đầu trang, không thấy thì dừng)."""
import io, pathlib, re, subprocess, sys
from pypdf import PdfReader, PdfWriter
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

DAU = pathlib.Path(__file__).resolve().parent.parent / "dau-chu-ky/dau_tron_sach.png"


def main(vao, ra, mm=40.0):
    x = subprocess.run(["pdftotext", "-bbox", "-l", "1", vao, "-"], capture_output=True, text=True, check=True).stdout
    tu = [(w, float(a), float(b), float(c), float(d)) for a, b, c, d, w in
          re.findall(r'xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]+)<', x)]
    ten = [i for i in range(len(tu) - 1) if tu[i][0] == "CÔNG" and tu[i + 1][0] == "TY"]
    wr = PdfWriter(clone_from=vao)
    ph, pw = float(wr.pages[0].mediabox.height), float(wr.pages[0].mediabox.width)
    if not ten or tu[ten[0]][2] > ph / 3 or "TRUNG KIÊN" not in " ".join(t[0] for t in tu[:60]):
        raise SystemExit("Không thấy tên công ty Trung Kiên ở đầu trang 1")
    _, x0, y0, _, y1 = tu[ten[0]]
    s = mm / 25.4 * 72
    left = max(8, x0 - s * 0.45)
    top = max(8, (y0 + y1) / 2 - s * 0.45)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(pw, ph))
    c.drawImage(ImageReader(str(DAU)), left, ph - top - s, width=s, height=s, mask="auto")
    c.save(); buf.seek(0)
    wr.pages[0].merge_page(PdfReader(buf).pages[0])
    wr.write(ra)
    print(f"{ra}: dấu treo {mm:g} mm, trái {left:.0f}pt, đỉnh {top:.0f}pt")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        raise SystemExit(__doc__)
    main(*sys.argv[1:3], *(float(v) for v in sys.argv[3:4]))
