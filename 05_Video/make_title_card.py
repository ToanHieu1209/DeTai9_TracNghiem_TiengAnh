# -*- coding: utf-8 -*-
"""
make_title_card.py - Tạo ảnh tiêu đề (title card) cho video demo.

Ảnh 1920x1080, dùng để chèn ở đầu video: tên đề tài, môn học, nhóm, thành viên.

Cách chạy: python make_title_card.py
"""

import os

from PIL import Image, ImageDraw, ImageFont

THU_MUC = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = r"C:\Windows\Fonts"
F_BOLD = os.path.join(FONT_DIR, "segoeuib.ttf")
F_SEMI = os.path.join(FONT_DIR, "seguisb.ttf")
F_REG = os.path.join(FONT_DIR, "segoeui.ttf")

NEN = "#0F172A"
CHU = "#F8FAFC"
PHU = "#94A3B8"
DIEM_NHAN = "#F59E0B"

THANH_VIEN = ["[Họ tên 1] - [MSSV]", "[Họ tên 2] - [MSSV]", "[Họ tên 3] - [MSSV]"]


def tao_anh():
    rong, cao = 1920, 1080
    anh = Image.new("RGB", (rong, cao), NEN)
    draw = ImageDraw.Draw(anh)

    # Dải màu nhấn bên trái
    draw.rectangle([0, 0, 14, cao], fill=DIEM_NHAN)

    f_nhan = ImageFont.truetype(F_SEMI, 26)
    f_ten = ImageFont.truetype(F_BOLD, 76)
    f_ten2 = ImageFont.truetype(F_BOLD, 76)
    f_mon = ImageFont.truetype(F_REG, 30)
    f_nhom = ImageFont.truetype(F_REG, 30)
    f_tv = ImageFont.truetype(F_REG, 27)

    le = 140
    draw.text((le, 190), "ĐỀ TÀI 9 · NHẬP MÔN LẬP TRÌNH", font=f_nhan, fill=DIEM_NHAN)
    draw.text((le, 260), "CHƯƠNG TRÌNH TRẢ LỜI", font=f_ten, fill=CHU)
    draw.text((le, 350), "CÂU HỎI TRẮC NGHIỆM TIẾNG ANH", font=f_ten2, fill=CHU)

    draw.line([le, 480, le + 780, 480], fill=DIEM_NHAN, width=4)

    draw.text((le, 530), "Môn học: Nhập môn lập trình", font=f_mon, fill=PHU)
    draw.text((le, 580), "Nhóm: [Số nhóm]   ·   Lớp: [Mã lớp]", font=f_nhom, fill=PHU)

    draw.text((le, 700), "THÀNH VIÊN NHÓM", font=f_nhan, fill=DIEM_NHAN)
    y = 760
    for tv in THANH_VIEN:
        draw.text((le, y), "•  " + tv, font=f_tv, fill=CHU)
        y += 46

    draw.text((le, 960), "Công nghệ: Python 3  ·  draw.io  ·  Git/GitHub",
              font=f_tv, fill=PHU)

    duong_dan = os.path.join(THU_MUC, "title_card.png")
    anh.save(duong_dan, "PNG", dpi=(96, 96))
    print("Đã tạo:", duong_dan, anh.size)


if __name__ == "__main__":
    tao_anh()
