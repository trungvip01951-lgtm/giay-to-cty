#!/usr/bin/env python3
"""Tự căn chỉnh cho gọn đẹp một văn bản Word (thường là mẫu của khách) mà KHÔNG đổi nội dung chữ:
- bỏ tô màu (highlight) sót lại;
- ô bảng đang căn đều hai bên (justify) chuyển sang căn trái (tránh chữ giãn cách 'Công   ty   TNHH');
- cho phép dòng bảng ngắt sang trang (bỏ cantSplit) để không để trống nửa trang; dòng tiêu đề bảng lặp lại ở trang sau;
- bảng nổi (floating) đưa về bảng thường; tiêu đề mục đi liền đoạn sau; khối ký không tách khỏi đoạn cuối;
- số trang ở chân trang dạng 'trang/tổng' mà tổng gõ cứng thì đổi sang trường NUMPAGES tự đếm.
Chạy: python3 cong-cu/can_chinh_docx.py vao.docx [ra.docx]   (không có ra thì ghi đè vao)"""
import copy, sys
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def _truong(rpr, instr, mau):
    """Tạo các run của một trường Word (vd NUMPAGES)."""
    out = []
    for kind, txt in (("begin", None), ("instr", instr), ("separate", None), ("text", mau), ("end", None)):
        rr = OxmlElement("w:r")
        if rpr is not None:
            rr.append(copy.deepcopy(rpr))
        if kind in ("begin", "separate", "end"):
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind); rr.append(e)
        elif kind == "instr":
            e = OxmlElement("w:instrText"); e.text = txt; e.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); rr.append(e)
        else:
            e = OxmlElement("w:t"); e.text = txt; rr.append(e)
        out.append(rr)
    return out


def tong_trang_tu_dong(part):
    """Chân trang dạng PAGE + '/3' (tổng gõ cứng) -> thay số tổng bằng trường NUMPAGES."""
    runs = [r for r in part._element.iter(qn("w:r")) if r.find(qn("w:t")) is not None]
    for i, r in enumerate(runs):
        t = r.find(qn("w:t")).text or ""
        if t.startswith("/") and t[1:].strip().isdigit():
            r.find(qn("w:t")).text = "/"; goc = r
        elif t.endswith("/") and i + 1 < len(runs) and (runs[i + 1].find(qn("w:t")).text or "").strip().isdigit():
            goc = runs[i + 1]; goc.find(qn("w:t")).text = ""
        else:
            continue
        for x in reversed(_truong(goc.find(qn("w:rPr")), " NUMPAGES ", "1")):
            goc.addnext(x)
        return True
    return False


def can_chinh(d):
    n_hl = 0
    for hl in list(d.element.body.iter(qn("w:highlight"))):
        hl.getparent().remove(hl); n_hl += 1
    for t in d.tables:
        tp = t._tbl.tblPr.find(qn("w:tblpPr"))      # bảng "nổi" làm chữ chạy lung tung -> đưa về bảng thường
        if tp is not None:
            t._tbl.tblPr.remove(tp)
        for row in t.rows:
            trPr = row._tr.trPr
            if trPr is not None:
                for cs in trPr.findall(qn("w:cantSplit")):
                    trPr.remove(cs)
            for c in row.cells:
                for p in c.paragraphs:
                    if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY or (p.alignment is None and p.style.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY):
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if len(t.rows) >= 4:
            trPr = t.rows[0]._tr.get_or_add_trPr()
            if trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))
    # tiêu đề mục (chữ đậm, ngắn) luôn đi cùng đoạn sau, không bị treo cuối trang
    for p_ in d.paragraphs:
        tx = p_.text.strip()
        if tx and len(tx) < 80 and p_.runs and all(r.bold for r in p_.runs if r.text.strip()):
            p_.paragraph_format.keep_with_next = True
    # khối ký cuối văn bản: bỏ dòng trống thừa phía trước, giữ liền với đoạn cuối
    body = d.element.body
    kids = [e for e in body if e.tag != qn("w:sectPr")]
    tbls = [i for i, e in enumerate(kids) if e.tag == qn("w:tbl")]
    if tbls and "ĐẠI DIỆN" in "".join(kids[tbls[-1]].itertext()).upper():
        i = tbls[-1] - 1
        while i >= 0 and kids[i].tag == qn("w:p") and not "".join(kids[i].itertext()).strip():
            body.remove(kids[i]); i -= 1
        if i >= 0 and kids[i].tag == qn("w:p"):
            from docx.text.paragraph import Paragraph
            Paragraph(kids[i], d._body).paragraph_format.keep_with_next = True
            for tr in kids[tbls[-1]].findall(qn("w:tr")):
                for pp in tr.iter(qn("w:p")):
                    Paragraph(pp, d._body).paragraph_format.keep_with_next = True
    n_ft = sum(tong_trang_tu_dong(s.footer) for s in d.sections if s.footer is not None)
    return n_hl, n_ft


if __name__ == "__main__":
    d = docx.Document(sys.argv[1])
    print("bỏ tô màu:", *can_chinh(d))
    d.save(sys.argv[2] if len(sys.argv) > 2 else sys.argv[1])
