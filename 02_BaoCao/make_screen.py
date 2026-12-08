# -*- coding: utf-8 -*-
"""
make_screen.py - Chụp lại màn hình console của chương trình (dạng ảnh) để chèn vào báo cáo.

Cách làm: chạy chương trình với dữ liệu nhập được kịch bản hoá, ghi lại toàn bộ
chuỗi đã in (kèm mã màu ANSI), sau đó vẽ lại thành ảnh cửa sổ terminal.

Cách chạy: python make_screen.py
"""

import os
import re
import sys
import builtins

from PIL import Image, ImageDraw, ImageFont

THU_MUC = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(os.path.dirname(THU_MUC), "01_Source")
sys.path.insert(0, SRC)

FONT_DIR = r"C:\Windows\Fonts"
F_REG = os.path.join(FONT_DIR, "consola.ttf")
F_BOLD = os.path.join(FONT_DIR, "consolab.ttf")

MAU_CHU = {
    "92": "#15803D",
    "91": "#B91C1C",
    "93": "#B45309",
    "96": "#0E7490",
    "1": "#111827",
    "0": "#1F2937",
}

RE_ANSI = re.compile(r"\x1b\[([0-9;]*)m")


def ghi_lai_man_hinh():
    """Chạy chương trình và ghi lại các dòng đã in."""
    import main

    main.time.sleep = lambda *a, **k: None
    main.cau_hinh_console()
    main.MAU["bat"] = True

    cac_dong = []
    print_goc = builtins.print

    def ghi(*args, **kwargs):
        cac_dong.append(" ".join(str(a) for a in args))

    builtins.print = ghi
    try:
        main.in_banner()
        main.hien_thi_menu()
        print("  Nhập lựa chọn của bạn (0-2): 1")

        dem = {"i": 0}

        def nhap(cau_hoi):
            dem["i"] += 1
            chu_cai_dung = main.chu_cai_cua(cau_hoi, cau_hoi["dap_an_dung"])
            if dem["i"] in (2, 5, 9):          # cố ý trả lời sai 3 câu
                tra_loi = [c for c in "abc" if c != chu_cai_dung][0]
            else:
                tra_loi = chu_cai_dung
            print(f"  Đáp án của bạn: {tra_loi}")
            return tra_loi

        danh_sach = main.chay_luot("vi_en", ham_nhap=nhap, tre_giay=0)
        main.in_ket_qua(danh_sach, "vi_en")
        print(f"  (Đã lưu kết quả vào tệp {main.TEP_LICH_SU})")
    finally:
        builtins.print = print_goc
    return cac_dong


def tach_mau(dong):
    """Tách một dòng có mã ANSI thành các đoạn (chữ, màu)."""
    doan = []
    vi_tri = 0
    mau = "0"
    for khop in RE_ANSI.finditer(dong):
        if khop.start() > vi_tri:
            doan.append((dong[vi_tri:khop.start()], MAU_CHU.get(mau, "#1F2937")))
        ma = (khop.group(1) or "0").split(";")[0] or "0"
        mau = ma if ma in MAU_CHU else "0"
        vi_tri = khop.end()
    if vi_tri < len(dong):
        doan.append((dong[vi_tri:], MAU_CHU.get(mau, "#1F2937")))
    return doan


def ve_anh(cac_dong, duong_dan, rong=980):
    dong_vat_ly = []
    for dong in cac_dong:
        dong_vat_ly.extend(str(dong).split("\n"))

    co_chu = 14
    font = ImageFont.truetype(F_REG, co_chu)
    chieu_cao_dong = int(co_chu * 1.55)
    le = 22
    thanh_tieu_de = 34
    cao = thanh_tieu_de + le * 2 + chieu_cao_dong * len(dong_vat_ly)

    anh = Image.new("RGB", (rong, cao), "#FFFFFF")
    draw = ImageDraw.Draw(anh)
    draw.rectangle([0, 0, rong, thanh_tieu_de - 1], fill="#E8EAED")
    for i, mau in enumerate(("#EF4444", "#F59E0B", "#10B981")):
        cx = 18 + i * 20
        draw.ellipse([cx - 5, thanh_tieu_de / 2 - 5, cx + 5, thanh_tieu_de / 2 + 5], fill=mau)
    draw.text((rong / 2, thanh_tieu_de / 2), "Command Prompt - python main.py",
              font=ImageFont.truetype(F_REG, 12), fill="#4B5563", anchor="mm")
    draw.line([0, thanh_tieu_de - 1, rong, thanh_tieu_de - 1], fill="#D1D5DB")

    y = thanh_tieu_de + le - 6
    for dong in dong_vat_ly:
        x = le
        for chu, mau in tach_mau(dong):
            if not chu:
                continue
            draw.text((x, y), chu, font=font, fill=mau)
            x += draw.textlength(chu, font=font)
        y += chieu_cao_dong
    anh.save(duong_dan, "PNG", dpi=(200, 200))
    return anh.size


def main():
    cac_dong = ghi_lai_man_hinh()
    # Ảnh 1: menu + 3 câu hỏi đầu
    cat_1 = cac_dong[:28]
    print("Ảnh 1:", ve_anh(cat_1, os.path.join(THU_MUC, "screen_menu.png")))
    # Ảnh 2: bảng kết quả cuối (điểm + danh sách câu sai)
    bat_dau = next(i for i, d in enumerate(cac_dong) if "KẾT QUẢ" in d)
    cat_2 = cac_dong[bat_dau - 2:bat_dau + 22]
    print("Ảnh 2:", ve_anh(cat_2, os.path.join(THU_MUC, "screen_result.png")))


if __name__ == "__main__":
    main()

