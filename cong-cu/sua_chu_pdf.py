#!/usr/bin/env python3
"""Sửa/điền chữ ngay trên PDF báo giá của phần mềm (giữ nguyên bố cục, màu). JSON: danh sách việc, mỗi việc 1 trong 2 kiểu:
 {"trang":1,"tim":"VAT 8%:","thanh":"VAT 10%:","canh":"phai|trai","kieu":"Bold","mau":"#000000","lan":0}   thay cụm chữ (nền lấy theo màu tại chỗ)
 {"trang":1,"sau":"Khách hàng:","cach":5,"xuong":0,"thanh":"CÔNG TY A","kieu":"Bold"}                      điền chữ sau 1 nhãn có sẵn
Bản gửi khách nên qua lam_ban_scan.py (chữ cũ bị che vẫn còn trong lớp chữ của PDF).
Chạy: python3 cong-cu/sua_chu_pdf.py vao.pdf viec.json ra.pdf"""
import io, json, re, subprocess, sys
from PIL import Image
from pypdf import PdfReader, PdfWriter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

for k in ("Regular", "Bold", "Italic", "BoldItalic"):
    pdfmetrics.registerFont(TTFont(k, f"/usr/share/fonts/truetype/liberation/LiberationSerif-{k}.ttf"))


def chu(pdf, n):
    t = subprocess.run(["pdftotext", "-bbox", "-f", str(n), "-l", str(n), pdf, "-"], capture_output=True, text=True, check=True).stdout
    return [(*map(float, x[:4]), x[4]) for x in re.findall(r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]*)</word>', t)]


def tim(w, cum, lan=0):
    tu = cum.split(); ra = []
    for i in range(len(w) - len(tu) + 1):
        if [x[4] for x in w[i:i + len(tu)]] == tu:
            ra.append((w[i][0], w[i][1], w[i + len(tu) - 1][2], w[i][3]))
    if len(ra) <= lan:
        raise SystemExit(f"Không thấy '{cum}' (lần {lan})")
    return ra[lan]


def main(vao, viec, ra):
    viec = json.load(open(viec, encoding="utf-8")); rd, wr = PdfReader(vao), PdfWriter()
    for n, pg in enumerate(rd.pages, 1):
        pw, ph = float(pg.mediabox.width), float(pg.mediabox.height)
        w = chu(vao, n); buf = io.BytesIO(); c = canvas.Canvas(buf, pagesize=(pw, ph))
        im = Image.open(io.BytesIO(subprocess.run(["pdftoppm", "-r", "72", "-png", "-f", str(n), "-l", str(n), vao], capture_output=True, check=True).stdout)).convert("RGB")
        for v in [x for x in viec if x["trang"] == n]:
            x0, y0, x1, y1 = tim(w, v.get("tim") or v["sau"], v.get("lan", 0))
            co = (y1 - y0) / 1.107; nen = y0 + co * 0.891; f = v.get("kieu", "Regular")
            if "tim" in v:
                r, g, b = im.getpixel((int(x0 - 3), int((y0 + y1) / 2)))
                c.setFillColorRGB(r / 255, g / 255, b / 255); c.rect(x0 - 1, ph - y1 - .3, x1 - x0 + 2, y1 - y0, stroke=0, fill=1)
                x = x1 - pdfmetrics.stringWidth(v["thanh"], f, co) if v.get("canh") == "phai" else x0
            else:
                x = x1 + v.get("cach", 5)
            c.setFillColor(v.get("mau", "#000000")); c.setFont(f, v.get("co", co))
            assert x + pdfmetrics.stringWidth(v["thanh"], f, v.get("co", co)) < pw - 30, "chữ tràn mép phải: " + v["thanh"]
            c.drawString(x, ph - nen - v.get("xuong", 0), v["thanh"])
        c.showPage(); c.save(); buf.seek(0)
        pg.merge_page(PdfReader(buf).pages[0]); wr.add_page(pg)
    wr.write(ra)


if __name__ == "__main__":
    main(*sys.argv[1:4])
