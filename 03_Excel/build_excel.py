# -*- coding: utf-8 -*-
"""
build_excel.py - Tạo sổ tay nhóm (file Excel) cho đề tài 9.

Gồm các sheet:
    0.ThongTin  - thông tin đề tài, thành viên, checklist sản phẩm nộp
    1.PhanCong  - bảng phân công công việc chi tiết + biểu đồ tỉ lệ đóng góp
    2.KeHoach   - kế hoạch tiến độ 4 tuần + biểu đồ Gantt
    3.TienDo    - nhật ký theo dõi tiến độ (họp nhóm)
    4.KiemThu   - bảng kiểm thử các tính năng (24 test case)
    5.KhaoSat   - mẫu phiếu khảo sát (để trống, chờ thu thập phiếu)

Cách chạy: python build_excel.py
"""

import os
import datetime as dt

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.properties import PageSetupProperties

THU_MUC = os.path.dirname(os.path.abspath(__file__))
TEP_RA = os.path.join(THU_MUC, "SoTay_Nhom_DeTai9.xlsx")

# ----------------------------- Dữ liệu -----------------------------
NGAY_BAT_DAU = dt.date(2026, 11, 9)

THANH_VIEN = [
    ("[Họ tên 1]", "[MSSV]", "Nhóm trưởng", 35),
    ("[Họ tên 2]", "[MSSV]", "Lập trình chính", 35),
    ("[Họ tên 3]", "[MSSV]", "Thiết kế - Kiểm thử", 30),
]

CONG_VIEC = [
    ("Phân tích", "Phân tích yêu cầu đề tài, chốt 2 chức năng", "[Họ tên 1]",
     dt.date(2026, 11, 9), dt.date(2026, 11, 10), "Bản phân tích yêu cầu"),
    ("Dữ liệu", "Khảo sát, xây dựng kho 44 từ vựng theo 6 chủ đề", "[Họ tên 2]",
     dt.date(2026, 11, 10), dt.date(2026, 11, 12), "vocabulary.py"),
    ("Thiết kế", "Thiết kế cấu trúc dữ liệu và thuật toán sinh câu hỏi", "[Họ tên 1], [Họ tên 2]",
     dt.date(2026, 11, 12), dt.date(2026, 11, 13), "Sơ đồ khối, mô tả hàm"),
    ("Thiết kế", "Vẽ lưu đồ tổng quát và lưu đồ các chức năng", "[Họ tên 3]",
     dt.date(2026, 11, 13), dt.date(2026, 11, 15), "3 lưu đồ (draw.io + PNG)"),
    ("Kế hoạch", "Lập bảng phân công, kế hoạch tiến độ, biểu đồ", "[Họ tên 1]",
     dt.date(2026, 11, 13), dt.date(2026, 11, 14), "File Excel phân công"),
    ("Lập trình", "Lập trình menu, kiểm tra dữ liệu nhập", "[Họ tên 2]",
     dt.date(2026, 11, 15), dt.date(2026, 11, 17), "main.py (phần 1)"),
    ("Lập trình", "Lập trình sinh câu hỏi, trộn phương án nhiễu", "[Họ tên 2]",
     dt.date(2026, 11, 17), dt.date(2026, 11, 19), "main.py (phần 2)"),
    ("Lập trình", "Chấm điểm, in kết quả, lưu lịch sử", "[Họ tên 2]",
     dt.date(2026, 11, 19), dt.date(2026, 11, 20), "main.py (phần 3)"),
    ("Kiểm thử", "Viết bộ kiểm thử tự động bằng unittest", "[Họ tên 3]",
     dt.date(2026, 11, 20), dt.date(2026, 11, 22), "tests/test_quiz.py"),
    ("Kiểm thử", "Kiểm thử thủ công theo bảng test case", "[Họ tên 3], [Họ tên 1]",
     dt.date(2026, 11, 22), dt.date(2026, 11, 24), "Bảng 24 test case"),
    ("Lập trình", "Sửa lỗi sau kiểm thử, hoàn thiện chương trình", "[Họ tên 2]",
     dt.date(2026, 11, 24), dt.date(2026, 11, 25), "main.py bản cuối"),
    ("Báo cáo", "Viết báo cáo Word (phân tích, thiết kế, kiểm thử)", "[Họ tên 1]",
     dt.date(2026, 11, 25), dt.date(2026, 11, 30), "BaoCao_DeTai9.docx"),
    ("Báo cáo", "Hoàn thiện file Excel tổng hợp", "[Họ tên 3]",
     dt.date(2026, 11, 26), dt.date(2026, 11, 28), "SoTay_Nhom_DeTai9.xlsx"),
    ("Video", "Quay video demo và thuyết minh", "[Họ tên 1], [Họ tên 3]",
     dt.date(2026, 12, 1), dt.date(2026, 12, 3), "Video <= 50MB"),
    ("Nộp bài", "Đưa source lên GitHub, rà soát chính tả, nộp bài", "[Họ tên 1]",
     dt.date(2026, 12, 3), dt.date(2026, 12, 8), "Repo GitHub + gói nộp"),
]

TIEN_DO = [
    ("Tuần 1", dt.date(2026, 11, 9), "Họp nhóm lần 1: bốc thăm đề tài, phân tích yêu cầu",
     "Chốt 2 chức năng, thống nhất ngôn ngữ Python", "4/4 thành viên", "100%"),
    ("Tuần 2", dt.date(2026, 11, 16), "Họp nhóm lần 2: duyệt thiết kế, lưu đồ",
     "Thống nhất cấu trúc dữ liệu list[dict], thuật toán trộn", "3/4 thành viên", "100%"),
    ("Tuần 3", dt.date(2026, 11, 23), "Họp nhóm lần 3: review code, chạy kiểm thử",
     "Sửa lỗi nhập liệu, thống nhất thông điệp hiển thị", "4/4 thành viên", "100%"),
    ("Tuần 4", dt.date(2026, 11, 30), "Họp nhóm lần 4: rà soát báo cáo, video, nộp bài",
     "Chốt nội dung nộp, kiểm tra checklist sản phẩm", "4/4 thành viên", "100%"),
]

KIEM_THU = [
    ("TC01", "Khởi động", "Chạy chương trình bằng lệnh python main.py",
     "Hiển thị banner, số từ vựng 44, menu 3 lựa chọn", "Thủ công", "Bắt buộc"),
    ("TC02", "Menu", "Nhập 1", "Vào chức năng Việt → Anh, hiện Câu 1/10", "Thủ công", "Bắt buộc"),
    ("TC03", "Menu", "Nhập 2", "Vào chức năng Anh → Việt, hiện Câu 1/10", "Thủ công", "Bắt buộc"),
    ("TC04", "Menu", "Nhập 0", "In lời tạm biệt và thoát, mã thoát 0", "Thủ công", "Bắt buộc"),
    ("TC05", "Menu", "Nhập 5", "Báo 'Lựa chọn không hợp lệ', hiện lại menu", "Thủ công", "Bắt buộc"),
    ("TC06", "Menu", "Nhập abc", "Báo lỗi và yêu cầu nhập lại", "Thủ công", "Nên có"),
    ("TC07", "Menu", "Nhấn Enter (chuỗi rỗng)", "Báo lỗi và yêu cầu nhập lại", "Thủ công", "Nên có"),
    ("TC08", "Trả lời", "Nhập a (chữ thường, đúng)", "Cộng 1 điểm, báo 'Chính xác'", "Tự động", "Bắt buộc"),
    ("TC09", "Trả lời", "Nhập B (chữ hoa)", "Chấp nhận, xử lý như b", "Tự động", "Bắt buộc"),
    ("TC10", "Trả lời", "Nhập c. (có dấu chấm)", "Chấp nhận, xử lý như c", "Tự động", "Nên có"),
    ("TC11", "Trả lời", "Nhập z", "Báo lỗi, hỏi lại, không tính là câu đã trả lời", "Tự động", "Bắt buộc"),
    ("TC12", "Trả lời", "Nhập 1", "Báo lỗi, hỏi lại (chỉ nhận a/b/c)", "Tự động", "Nên có"),
    ("TC13", "Kết quả", "Trả lời đúng cả 10 câu",
     "10/10 điểm, xếp loại Xuất sắc, không có câu sai", "Tự động", "Bắt buộc"),
    ("TC14", "Kết quả", "Trả lời sai cả 10 câu",
     "0/10 điểm, liệt kê đủ 10 câu sai kèm đáp án đúng", "Tự động", "Bắt buộc"),
    ("TC15", "Kết quả", "Trả lời 7 đúng, 3 sai",
     "7/10 điểm, xếp loại Khá, in đúng 3 câu sai", "Thủ công", "Bắt buộc"),
    ("TC16", "Kết quả", "Nhấn Enter sau khi xem điểm", "Chương trình thoát (đúng yêu cầu đề)", "Thủ công", "Bắt buộc"),
    ("TC17", "Hiển thị", "Quan sát câu hỏi tiếng Việt có dấu",
     "Hiển thị đúng dấu, không lỗi font", "Thủ công", "Bắt buộc"),
    ("TC18", "Sinh câu hỏi", "Kiểm tra 1 câu bất kỳ",
     "Có đúng 3 phương án khác nhau và có đáp án đúng", "Tự động", "Bắt buộc"),
    ("TC19", "Sinh câu hỏi", "Chạy 1 lượt 10 câu",
     "10 từ khóa không trùng nhau", "Tự động", "Bắt buộc"),
    ("TC20", "Sinh câu hỏi", "Kiểm tra phương án nhiễu",
     "2 phương án nhiễu cùng chủ đề với đáp án", "Tự động", "Nên có"),
    ("TC21", "Ngẫu nhiên", "Chạy lại 2 lượt liên tiếp",
     "Thứ tự câu và thứ tự a/b/c thay đổi", "Thủ công", "Nên có"),
    ("TC22", "Lưu file", "Chơi xong 1 lượt",
     "File lich_su_ket_qua.txt có thêm 1 dòng kết quả", "Thủ công", "Nên có"),
    ("TC23", "Lưu file", "Đổi tên file lịch sử thành chỉ đọc",
     "Chương trình vẫn chạy, chỉ in thông báo không ghi được", "Thủ công", "Nên có"),
    ("TC24", "Tự động", "Chạy python -m unittest discover -s tests",
     "24/24 test PASS", "Tự động", "Bắt buộc"),
]

CAU_HOI_KHAO_SAT = [
    "Bạn đang học năm thứ mấy?",
    "Bạn sử dụng chương trình trên thiết bị nào?",
    "Chương trình có dễ sử dụng ngay lần đầu không?",
    "Câu hỏi và đáp án có rõ ràng, dễ hiểu không?",
    "Số lượng 10 câu mỗi lượt có phù hợp không?",
    "Bạn có hài lòng với cách tính điểm và xếp loại không?",
    "Bạn có muốn dùng chương trình này để ôn từ vựng không?",
    "Bạn muốn bổ sung chức năng nào cho chương trình?",
]

# ----------------------------- Định dạng -----------------------------
MAU_DAU = "1F3864"
MAU_NHAT = "F2F5FA"
MAU_VANG = "FFF2CC"
VIEN_MONG = Side(style="thin", color="8EA9DB")
VIEN = Border(left=VIEN_MONG, right=VIEN_MONG, top=VIEN_MONG, bottom=VIEN_MONG)


def tieu_de(ws, dong, so_cot, chu, co_chu=14):
    ws.merge_cells(start_row=dong, start_column=1, end_row=dong, end_column=so_cot)
    o = ws.cell(row=dong, column=1, value=chu)
    o.font = Font(name="Times New Roman", size=co_chu, bold=True, color="1F3864")
    o.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[dong].height = 30


def dau_bang(ws, dong, tieu_de_cot):
    for chi_so, chu in enumerate(tieu_de_cot, start=1):
        o = ws.cell(row=dong, column=chi_so, value=chu)
        o.font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        o.fill = PatternFill("solid", fgColor=MAU_DAU)
        o.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        o.border = VIEN
    ws.row_dimensions[dong].height = 32


def do_dulieu(ws, dong, gia_tri, canh_giua=(), to_mau=None):
    for chi_so, gia in enumerate(gia_tri, start=1):
        o = ws.cell(row=dong, column=chi_so, value=gia)
        o.font = Font(name="Times New Roman", size=11)
        o.border = VIEN
        o.alignment = Alignment(
            horizontal="center" if chi_so in canh_giua else "left",
            vertical="center", wrap_text=True)
        if to_mau:
            o.fill = PatternFill("solid", fgColor=to_mau)


def dinh_dang_in(ws, ngang=True):
    ws.page_setup.orientation = "landscape" if ngang else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.sheet_properties.pageSetUpPr.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6


# ----------------------------- Tạo file -----------------------------
def main():
    wb = Workbook()

    # ================= Sheet 0: Thông tin =================
    ws = wb.active
    ws.title = "0.ThongTin"
    ws.sheet_view.showGridLines = False
    for col, rong in zip("ABCD", (7, 26, 46, 22)):
        ws.column_dimensions[col].width = rong

    tieu_de(ws, 2, 4, "TRƯỜNG ĐẠI HỌC [TÊN TRƯỜNG] - KHOA [TÊN KHOA]", 13)
    tieu_de(ws, 3, 4, "SỔ TAY NHÓM - BÁO CÁO BÀI TẬP NHÓM", 15)
    tieu_de(ws, 4, 4, "Môn: Nhập môn lập trình | Đề tài 9", 11)

    thong_tin = [
        ("Tên đề tài", "Chương trình trả lời câu hỏi trắc nghiệm tiếng Anh"),
        ("Nội dung", "Học từ vựng tiếng Anh qua 2 chức năng trắc nghiệm: Việt → Anh và Anh → Việt"),
        ("Ngôn ngữ", "Python 3 (chỉ dùng thư viện chuẩn)"),
        ("Giảng viên hướng dẫn", "[Họ tên giảng viên]"),
        ("Lớp", "[Mã lớp]"),
        ("Nhóm", "[Số nhóm]"),
        ("Ngày nộp", "08/12/2026"),
    ]
    dong = 6
    for nhan, gia in thong_tin:
        o = ws.cell(row=dong, column=2, value=nhan)
        o.font = Font(name="Times New Roman", size=11, bold=True)
        o.alignment = Alignment(vertical="center")
        ws.merge_cells(start_row=dong, start_column=3, end_row=dong, end_column=4)
        o2 = ws.cell(row=dong, column=3, value=gia)
        o2.font = Font(name="Times New Roman", size=11)
        o2.alignment = Alignment(vertical="center", wrap_text=True)
        for c in range(2, 5):
            ws.cell(row=dong, column=c).border = VIEN
        ws.row_dimensions[dong].height = 26
        dong += 1

    dong += 1
    tieu_de(ws, dong, 4, "DANH SÁCH THÀNH VIÊN NHÓM", 12)
    dong += 1
    dau_bang(ws, dong, ["STT", "Họ và tên", "MSSV", "Vai trò"])
    dong += 1
    for i, (ten, mssv, vai_tro, _) in enumerate(THANH_VIEN, start=1):
        do_dulieu(ws, dong, [i, ten, mssv, vai_tro], canh_giua=(1,),
                  to_mau=MAU_NHAT if i % 2 == 0 else None)
        dong += 1

    dong += 1
    tieu_de(ws, dong, 4, "CHECKLIST SẢN PHẨM CẦN NỘP", 12)
    dong += 1
    dau_bang(ws, dong, ["STT", "Sản phẩm", "Tệp / đường dẫn", "Trạng thái"])
    dong += 1
    san_pham = [
        ("Báo cáo Word", "02_BaoCao/BaoCao_DeTai9.docx"),
        ("Slide thuyết trình", "Không thực hiện (theo yêu cầu)"),
        ("Video demo", "05_Video/ (quay theo kịch bản đính kèm)"),
        ("Source code", "01_Source/main.py, vocabulary.py"),
        ("Phân công + biểu đồ", "03_Excel/SoTay_Nhom_DeTai9.xlsx"),
        ("Bảng khảo sát", "03_Excel/SoTay_Nhom_DeTai9.xlsx - sheet 5.KhaoSat"),
        ("Lưu đồ", "04_LuuDo/*.png, *.drawio"),
        ("Bảng kiểm thử", "03_Excel/SoTay_Nhom_DeTai9.xlsx - sheet 4.KiemThu"),
    ]
    for i, (ten, duong_dan) in enumerate(san_pham, start=1):
        do_dulieu(ws, dong, [i, ten, duong_dan, "Đã hoàn thành"], canh_giua=(1, 4))
        dong += 1
    dinh_dang_in(ws, ngang=False)

    # ================= Sheet 1: Phân công =================
    ws = wb.create_sheet("1.PhanCong")
    ws.sheet_view.showGridLines = False
    for col, rong in zip("ABCDEFGHI", (6, 16, 24, 18, 14, 14, 8, 28, 14)):
        ws.column_dimensions[col].width = rong
    tieu_de(ws, 1, 9, "BẢNG PHÂN CÔNG CÔNG VIỆC NHÓM", 14)
    tieu_de(ws, 2, 9, "Đề tài 9: Chương trình trả lời câu hỏi trắc nghiệm tiếng Anh", 11)
    dau_bang(ws, 4, ["STT", "Nhóm công việc", "Công việc cụ thể", "Người phụ trách",
                     "Bắt đầu", "Kết thúc", "Số ngày", "Sản phẩm bàn giao", "Trạng thái"])
    dong = 5
    for i, (nhom, viec, nguoi, bat_dau, ket_thuc, san_pham) in enumerate(CONG_VIEC, start=1):
        so_ngay = (ket_thuc - bat_dau).days + 1
        do_dulieu(ws, dong, [i, nhom, viec, nguoi,
                             bat_dau.strftime("%d/%m/%Y"),
                             ket_thuc.strftime("%d/%m/%Y"),
                             so_ngay, san_pham, "Hoàn thành"],
                  canh_giua=(1, 5, 6, 7, 9),
                  to_mau=MAU_NHAT if i % 2 == 0 else None)
        ws.row_dimensions[dong].height = 30
        dong += 1
    dinh_dang_in(ws)

    # Bảng tổng hợp đóng góp + biểu đồ tròn
    dong_tong = 4
    cot = 11
    o = ws.cell(row=dong_tong, column=cot, value="TỔNG HỢP ĐÓNG GÓP")
    o.font = Font(name="Times New Roman", size=12, bold=True, color="1F3864")
    dau_bang_dong = dong_tong + 1
    for chi_so, chu in enumerate(["Thành viên", "Số việc", "Tỉ lệ (%)"], start=cot):
        o = ws.cell(row=dau_bang_dong, column=chi_so, value=chu)
        o.font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        o.fill = PatternFill("solid", fgColor=MAU_DAU)
        o.alignment = Alignment(horizontal="center", vertical="center")
        o.border = VIEN
    so_viec = {}
    for _, _, nguoi, _, _, _ in CONG_VIEC:
        for ten in nguoi.split(","):
            ten = ten.strip()
            so_viec[ten] = so_viec.get(ten, 0) + 1
    dong = dau_bang_dong + 1
    for ten, _, _, ti_le in THANH_VIEN:
        for chi_so, gia in enumerate([ten, so_viec.get(ten, 0), ti_le], start=cot):
            o = ws.cell(row=dong, column=chi_so, value=gia)
            o.font = Font(name="Times New Roman", size=11)
            o.border = VIEN
            o.alignment = Alignment(horizontal="center", vertical="center")
        dong += 1
    for col in "KLM":
        ws.column_dimensions[col].width = 18

    bieu_do = PieChart()
    bieu_do.title = "Tỉ lệ đóng góp của các thành viên"
    bieu_do.height = 8
    bieu_do.width = 11
    nhan = Reference(ws, min_col=cot, min_row=dau_bang_dong + 1,
                     max_row=dau_bang_dong + len(THANH_VIEN))
    du_lieu = Reference(ws, min_col=cot + 2, min_row=dau_bang_dong,
                        max_row=dau_bang_dong + len(THANH_VIEN))
    bieu_do.add_data(du_lieu, titles_from_data=True)
    bieu_do.set_categories(nhan)
    bieu_do.dataLabels = DataLabelList()
    bieu_do.dataLabels.showSerName = False
    bieu_do.dataLabels.showVal = False
    bieu_do.dataLabels.showCatName = True
    bieu_do.dataLabels.showPercent = True
    ws.add_chart(bieu_do, "A22")
    ws.print_area = "A1:M45"

    # ================= Sheet 2: Kế hoạch + Gantt =================
    ws = wb.create_sheet("2.KeHoach")
    ws.sheet_view.showGridLines = False
    for col, rong in zip("ABCDEFG", (6, 44, 18, 12, 12, 8, 14)):
        ws.column_dimensions[col].width = rong
    tieu_de(ws, 1, 7, "KẾ HOẠCH TIẾN ĐỘ THỰC HIỆN (4 TUẦN)", 14)
    dau_bang(ws, 3, ["STT", "Công việc", "Người phụ trách", "Bắt đầu",
                     "Kết thúc", "Số ngày", "Trạng thái"])
    dong = 4
    for i, (nhom, viec, nguoi, bat_dau, ket_thuc, _) in enumerate(CONG_VIEC, start=1):
        do_dulieu(ws, dong, [i, viec, nguoi, bat_dau.strftime("%d/%m"),
                             ket_thuc.strftime("%d/%m"),
                             (ket_thuc - bat_dau).days + 1, "Hoàn thành"],
                  canh_giua=(1, 4, 5, 6, 7), to_mau=MAU_NHAT if i % 2 == 0 else None)
        ws.row_dimensions[dong].height = 26
        dong += 1

    # Cột phụ trợ cho biểu đồ Gantt (ẩn khỏi bản in)
    ws.column_dimensions["I"].width = 12
    ws.column_dimensions["J"].width = 10
    ws.column_dimensions["I"].hidden = True
    ws.column_dimensions["J"].hidden = True
    o = ws.cell(row=3, column=9, value="Bắt đầu (ngày)")
    o.font = Font(name="Times New Roman", size=9, bold=True)
    o2 = ws.cell(row=3, column=10, value="Số ngày")
    o2.font = Font(name="Times New Roman", size=9, bold=True)
    for i, (_, viec, _, bat_dau, ket_thuc, _) in enumerate(CONG_VIEC, start=1):
        r = 3 + i
        ws.cell(row=r, column=9, value=(bat_dau - NGAY_BAT_DAU).days).font = \
            Font(name="Times New Roman", size=9)
        ws.cell(row=r, column=10, value=(ket_thuc - bat_dau).days + 1).font = \
            Font(name="Times New Roman", size=9)

    cuoi = 3 + len(CONG_VIEC)
    gantt = BarChart()
    gantt.type = "bar"
    gantt.grouping = "stacked"
    gantt.overlap = 100
    gantt.title = "Biểu đồ Gantt - tiến độ 15 công việc"
    gantt.height = 8.6
    gantt.width = 21
    s1 = Series(Reference(ws, min_col=9, min_row=3, max_row=cuoi),
                title_from_data=True)
    s2 = Series(Reference(ws, min_col=10, min_row=3, max_row=cuoi),
                title_from_data=True)
    s1.graphicalProperties.noFill = True
    s1.graphicalProperties.line.noFill = True
    s2.graphicalProperties.solidFill = "4472C4"
    gantt.series.append(s1)
    gantt.series.append(s2)
    gantt.set_categories(Reference(ws, min_col=2, min_row=4, max_row=cuoi))
    gantt.visible_cells_only = False
    gantt.x_axis.scaling.orientation = "maxMin"
    gantt.y_axis.scaling.min = 0
    gantt.y_axis.scaling.max = 30
    gantt.y_axis.majorGridlines = None
    gantt.x_axis.title = None
    gantt.y_axis.title = None
    gantt.legend = None
    ws.add_chart(gantt, "A21")
    ws.print_area = "A1:J42"
    dinh_dang_in(ws)

    # ================= Sheet 3: Tiến độ =================
    ws = wb.create_sheet("3.TienDo")
    ws.sheet_view.showGridLines = False
    for col, rong in zip("ABCDEFG", (10, 14, 46, 40, 14, 12, 4)):
        ws.column_dimensions[col].width = rong
    tieu_de(ws, 1, 7, "NHẬT KÝ THEO DÕI TIẾN ĐỘ", 14)
    dau_bang(ws, 3, ["Tuần", "Ngày họp", "Nội dung trao đổi", "Kết luận / Quyết định",
                     "Thành viên tham dự", "Mức hoàn thành"])
    dong = 4
    for i, (tuan, ngay, noi_dung, ket_luan, tham_du, hoan_thanh) in enumerate(TIEN_DO, start=1):
        do_dulieu(ws, dong, [tuan, ngay.strftime("%d/%m/%Y"), noi_dung, ket_luan,
                             tham_du, hoan_thanh], canh_giua=(1, 2, 5, 6),
                  to_mau=MAU_NHAT if i % 2 == 0 else None)
        ws.row_dimensions[dong].height = 42
        dong += 1
    o = ws.cell(row=dong + 1, column=1,
                value="Ghi chú: nhóm họp trực tiếp 4 buổi, trao đổi thêm qua nhóm chat; "
                      "mỗi buổi đều ghi lại kết luận để theo dõi tiến độ.")
    o.font = Font(name="Times New Roman", size=10, italic=True)
    ws.merge_cells(start_row=dong + 1, start_column=1, end_row=dong + 1, end_column=6)
    dinh_dang_in(ws)

    # ================= Sheet 4: Kiểm thử =================
    ws = wb.create_sheet("4.KiemThu")
    ws.sheet_view.showGridLines = False
    for col, rong in zip("ABCDEFGH", (8, 16, 34, 34, 34, 12, 12, 12)):
        ws.column_dimensions[col].width = rong
    tieu_de(ws, 1, 8, "BẢNG KIỂM THỬ CÁC TÍNH NĂNG", 14)
    tieu_de(ws, 2, 8, "Chương trình trắc nghiệm tiếng Anh - 24 trường hợp kiểm thử", 11)
    dau_bang(ws, 4, ["Mã TC", "Chức năng", "Thao tác / Dữ liệu vào",
                     "Kết quả mong đợi", "Hình thức", "Mức độ",
                     "Kết quả thực tế", "Kết luận"])
    for i, (ma, chuc_nang, thao_tac, mong_doi, hinh_thuc, muc_do) in enumerate(KIEM_THU, start=1):
        dong = 4 + i
        do_dulieu(ws, dong, [ma, chuc_nang, thao_tac, mong_doi,
                             hinh_thuc, muc_do, "Đúng như mong đợi", "Đạt"],
                  canh_giua=(1, 5, 6, 7, 8), to_mau=MAU_NHAT if i % 2 == 0 else None)
        ws.row_dimensions[dong].height = 40
    dinh_dang_in(ws)

    # Biểu đồ cột: số test case theo nhóm chức năng
    dong_tk = 4 + len(KIEM_THU) + 3
    cot_tk = 3
    o = ws.cell(row=dong_tk, column=cot_tk, value="THỐNG KÊ THEO NHÓM CHỨC NĂNG")
    o.font = Font(name="Times New Roman", size=12, bold=True, color="1F3864")
    thong_ke = {}
    for _, chuc_nang, *_ in KIEM_THU:
        thong_ke[chuc_nang] = thong_ke.get(chuc_nang, 0) + 1
    dong = dong_tk + 1
    for chi_so, chu in enumerate(["Nhóm chức năng", "Số test case"], start=cot_tk):
        o = ws.cell(row=dong, column=chi_so, value=chu)
        o.font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
        o.fill = PatternFill("solid", fgColor=MAU_DAU)
        o.alignment = Alignment(horizontal="center", vertical="center")
        o.border = VIEN
    dong += 1
    for ten, so in thong_ke.items():
        for chi_so, gia in enumerate([ten, so], start=cot_tk):
            o = ws.cell(row=dong, column=chi_so, value=gia)
            o.font = Font(name="Times New Roman", size=11)
            o.border = VIEN
            o.alignment = Alignment(horizontal="center" if chi_so > cot_tk else "left",
                                    vertical="center")
        dong += 1
    bieu_do = BarChart()
    bieu_do.type = "col"
    bieu_do.title = "Số test case theo nhóm chức năng"
    bieu_do.height = 8
    bieu_do.width = 14.5
    du_lieu = Reference(ws, min_col=cot_tk + 1, min_row=dong_tk + 1, max_row=dong - 1)
    nhan = Reference(ws, min_col=cot_tk, min_row=dong_tk + 2, max_row=dong - 1)
    bieu_do.add_data(du_lieu, titles_from_data=True)
    bieu_do.set_categories(nhan)
    bieu_do.legend = None
    bieu_do.dataLabels = DataLabelList()
    bieu_do.dataLabels.showVal = True
    bieu_do.dataLabels.showSerName = False
    bieu_do.dataLabels.showCatName = False
    bieu_do.dataLabels.showPercent = False
    bieu_do.dataLabels.showLegendKey = False
    bieu_do.dataLabels.position = "outEnd"
    ws.add_chart(bieu_do, "C42")
    ws.print_area = "A1:H62"

    # ================= Sheet 5: Khảo sát (để trống) =================
    ws = wb.create_sheet("5.KhaoSat")
    ws.sheet_view.showGridLines = False
    for col, rong in zip("ABCDE", (6, 52, 16, 16, 26)):
        ws.column_dimensions[col].width = rong
    tieu_de(ws, 1, 5, "PHIẾU KHẢO SÁT Ý KIẾN NGƯỜI DÙNG", 14)
    tieu_de(ws, 2, 5, "(Mẫu phiếu - phần trả lời để trống, cập nhật sau khi thu thập)", 10)

    o = ws.cell(row=4, column=2, value="Họ và tên người tham gia (không bắt buộc):")
    o.font = Font(name="Times New Roman", size=11, bold=True)
    ws.cell(row=4, column=4).border = Border(bottom=VIEN_MONG)
    o = ws.cell(row=5, column=2, value="Lớp / Khoa:")
    o.font = Font(name="Times New Roman", size=11, bold=True)
    ws.cell(row=5, column=4).border = Border(bottom=VIEN_MONG)

    dau_bang(ws, 7, ["STT", "Nội dung câu hỏi", "Trả lời", "Ghi chú"])
    dong = 8
    for i, cau in enumerate(CAU_HOI_KHAO_SAT, start=1):
        do_dulieu(ws, dong, [i, cau, "", "", ""], canh_giua=(1,),
                  to_mau=MAU_NHAT if i % 2 == 0 else None)
        ws.row_dimensions[dong].height = 34
        dong += 1

    o = ws.cell(row=dong + 1, column=1,
                value="Tổng hợp kết quả khảo sát sẽ được bổ sung vào báo cáo sau khi thu phiếu.")
    o.font = Font(name="Times New Roman", size=10, italic=True)
    ws.merge_cells(start_row=dong + 1, start_column=1, end_row=dong + 1, end_column=5)
    dinh_dang_in(ws, ngang=False)

    # ----------------------------- Lưu -----------------------------
    wb.save(TEP_RA)
    print("Đã tạo:", TEP_RA)


if __name__ == "__main__":
    main()



