#!/usr/bin/env python3
"""Kiểm danh bạ khách (CHỈ ĐỌC): thiếu tên/MST/địa chỉ, MST sai dạng hoặc trùng, số tài khoản lạ/trùng, thiếu đại diện/điện thoại.
Chạy: python3 cong-cu/kiem_danh_ba.py [--day-du]   (mặc định chỉ in dòng có vấn đề nặng: thiếu tên, thiếu/sai/trùng MST, STK lạ/trùng)"""
import collections, json, pathlib, re, sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
d = json.load(open(ROOT / "du-lieu/khach_hang.json", encoding="utf-8"))
tk = json.load(open(ROOT / "du-lieu/cong_ty_trung_kien.json", encoding="utf-8"))["cong_ty"]
kh = d["khach_hang"]
day_du = "--day-du" in sys.argv
mst = collections.Counter(x.get("mst") for x in kh if x.get("mst"))
stk = collections.Counter(re.sub(r"\D", "", x.get("stk", "")) for x in kh if x.get("stk"))
stk_tk = re.sub(r"\D", "", tk["ngan_hang"]["so_tk"])
nang, nhe = [], []
for x in kh:
    ten = x.get("ten") or f"(chưa có tên – mã {x.get('ma')})"
    if not x.get("ten"): nang.append(f"{ten}: thiếu tên công ty")
    m = x.get("mst", "")
    if not m: nang.append(f"{ten}: thiếu MST")
    elif not re.fullmatch(r"\d{10}(-\d{3})?", m): nang.append(f"{ten}: MST '{m}' sai dạng (10 số hoặc 10 số-3 số)")
    elif mst[m] > 1: nang.append(f"{ten}: MST {m} trùng với khách khác")
    s = re.sub(r"\D", "", x.get("stk", ""))
    if x.get("stk") and not 6 <= len(s) <= 19: nang.append(f"{ten}: số tài khoản '{x['stk']}' lạ")
    if s and stk[s] > 1: nang.append(f"{ten}: số tài khoản {s} trùng với khách khác")
    if s and s == stk_tk: nang.append(f"{ten}: số tài khoản trùng của Trung Kiên")
    if x.get("stk") and not x.get("ngan_hang"): nang.append(f"{ten}: có STK nhưng thiếu tên ngân hàng")
    thieu = [n for k, n in [("dia_chi", "địa chỉ"), ("dai_dien", "đại diện"), ("chuc_vu", "chức vụ"), ("dien_thoai", "điện thoại"), ("stk", "STK")] if not x.get(k)]
    if thieu: nhe.append(f"{ten}: thiếu {', '.join(thieu)}")
print(f"Danh bạ: {len(kh)} khách, {len(d.get('nha_cung_cap', []))} nhà cung cấp")
print(f"VẤN ĐỀ CẦN XỬ LÝ ({len(nang)}):"); print("\n".join("- " + x for x in nang) or "- không có")
print(f"THIẾU THÔNG TIN PHỤ: {len(nhe)} khách" + ("" if day_du else " (thêm --day-du để xem)"))
if day_du: print("\n".join("- " + x for x in nhe))
