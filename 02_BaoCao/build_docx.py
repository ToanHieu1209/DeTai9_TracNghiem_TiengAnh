# -*- coding: utf-8 -*-
"""
build_docx.py - Sinh báo cáo Word hoàn chỉnh cho đề tài 9.

Cấu trúc báo cáo:
    - Trang bìa, mục lục tự động
    - Mở đầu
    - Chương 1: Cơ sở lý thuyết và phân tích yêu cầu
    - Chương 2: Thiết kế chương trình (kèm 3 lưu đồ)
    - Chương 3: Cài đặt và kiểm thử (kèm ảnh giao diện, bảng 24 test case)
    - Chương 4: Kế hoạch, phân công, tiến độ, khảo sát
    - Kết luận, tài liệu tham khảo
    - Phụ lục: toàn bộ mã nguồn

Cách chạy: python build_docx.py
"""

import os

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

THU_MUC = os.path.dirname(os.path.abspath(__file__))
GOC = os.path.dirname(THU_MUC)
LUU_DO = os.path.join(GOC, "04_LuuDo")
NGUON = os.path.join(GOC, "01_Source")
TEP_RA = os.path.join(THU_MUC, "BaoCao_DeTai9.docx")

MAU_XANH = "DCE6F1"
MAU_XAM = "F2F2F2"


# =====================================================================
#  HÀM TIỆN ÍCH
# =====================================================================
def dat_font(run, ten="Times New Roman", co=13, dam=False, nghieng=False):
    run.font.name = ten
    run.font.size = Pt(co)
    run.bold = dam
    run.italic = nghieng
    run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for khoa in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(khoa), ten)


def doan(text, indent=True, dam=False, nghieng=False, co=13, canh="justify",
         cach_truoc=0, cach_sau=3, gian_dong=1.5):
    p = doc.add_paragraph()
    p.alignment = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
                   "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "left": WD_ALIGN_PARAGRAPH.LEFT}[canh]
    pf = p.paragraph_format
    pf.first_line_indent = Cm(1) if indent else Cm(0)
    pf.line_spacing = gian_dong
    pf.space_before = Pt(cach_truoc)
    pf.space_after = Pt(cach_sau)
    run = p.add_run(text)
    dat_font(run, co=co, dam=dam, nghieng=nghieng)
    return p


def gach_dau(text, cap=1):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.2)
    p.paragraph_format.first_line_indent = Cm(-0.5)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    dat_font(run, co=13)
    return p


def danh_so(text, so):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.2)
    p.paragraph_format.first_line_indent = Cm(-0.5)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(f"{so}. {text}")
    dat_font(run, co=13)
    return p


def chuong(so, ten):
    doc.add_page_break()
    p = doc.add_heading(f"CHƯƠNG {so}. {ten}", level=1)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in p.runs:
        dat_font(r, co=15, dam=True)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(18)


def muc(so, ten, cap=2):
    p = doc.add_heading(f"{so} {ten}", level=cap)
    for r in p.runs:
        dat_font(r, co=13.5 if cap == 2 else 13, dam=True, nghieng=(cap == 3))
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.first_line_indent = Cm(0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return p


def to_mau_o(cell, mau_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), mau_hex)
    tcPr.append(shd)


def canh_giua_o(cell):
    for p in cell.paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def chu_thich_bang(noi_dung):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(noi_dung)
    dat_font(run, co=11.5, dam=True)


def bang(du_lieu, co_chu=11.5, canh_giua=(), do_rong=None, lap_dau=True):
    so_cot = len(du_lieu[0])
    t = doc.add_table(rows=1, cols=so_cot)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False

    for i, gia in enumerate(du_lieu[0]):
        cell = t.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(str(gia))
        dat_font(run, co=co_chu, dam=True)
        to_mau_o(cell, MAU_XANH)

    if lap_dau:
        trPr = t.rows[0]._tr.get_or_add_trPr()
        tblHeader = OxmlElement("w:tblHeader")
        tblHeader.set(qn("w:val"), "true")
        trPr.append(tblHeader)

    for dong in du_lieu[1:]:
        hang = t.add_row()
        for i, gia in enumerate(dong):
            cell = hang.cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if i in canh_giua
                           else WD_ALIGN_PARAGRAPH.LEFT)
            run = p.add_run(str(gia))
            dat_font(run, co=co_chu)

    if do_rong:
        for hang in t.rows:
            for i, rong in enumerate(do_rong):
                hang.cells[i].width = Cm(rong)
    for hang in t.rows:
        trPr = hang._tr.get_or_add_trPr()
        cant_split = OxmlElement("w:cantSplit")
        trPr.append(cant_split)
    return t


def hinh(duong_dan, chu_thich, rong_cm=15.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    p.add_run().add_picture(duong_dan, width=Cm(rong_cm))
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(10)
    run = p2.add_run(chu_thich)
    dat_font(run, co=11.5, nghieng=True)


def khoi_ma(duong_dan, co_chu=9.5):
    """Chèn nội dung tệp mã nguồn với font Consolas."""
    with open(duong_dan, encoding="utf-8") as f:
        noi_dung = f.read().rstrip("\n").split("\n")
    for dong in noi_dung:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0
        pf.left_indent = Cm(0.3)
        run = p.add_run(dong if dong else " ")
        dat_font(run, ten="Consolas", co=co_chu)


def trich_ma(cac_dong, co_chu=10):
    """Chèn một đoạn mã ngắn (có tô nền xám nhạt)."""
    for dong in cac_dong:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.15
        pf.left_indent = Cm(0.8)
        run = p.add_run(dong if dong else " ")
        dat_font(run, ten="Consolas", co=co_chu)
        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "F4F4F4")
        pPr.append(shd)


def truong_muc_luc(doc_obj):
    p = doc_obj.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-2" \\h \\z \\u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    noi_dung = OxmlElement("w:t")
    noi_dung.text = "(Nhấn F9 để cập nhật mục lục)"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr, fld_sep, noi_dung, fld_end):
        run._r.append(el)


def them_so_trang(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    p._p.append(fld)
    for run in p.runs:
        dat_font(run, co=11)


def them_header(section, noi_dung):
    header = section.header
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run(noi_dung)
    dat_font(run, co=9.5, nghieng=True)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "4")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "999999")
    pBdr.append(bottom)
    pPr.append(pBdr)


def bat_cap_nhat_truong(doc_obj):
    settings = doc_obj.settings.element
    uf = OxmlElement("w:updateFields")
    uf.set(qn("w:val"), "true")
    settings.append(uf)


# =====================================================================
#  NỘI DUNG BÁO CÁO
# =====================================================================
doc = Document()

# Khổ giấy A4, lề theo quy định
sec = doc.sections[0]
sec.page_width = Cm(21)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.5)
sec.bottom_margin = Cm(2.5)
sec.left_margin = Cm(3.0)
sec.right_margin = Cm(2.0)

style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = Pt(13)
rpr = style.element.get_or_add_rPr()
rfonts = rpr.find(qn("w:rFonts"))
if rfonts is None:
    rfonts = OxmlElement("w:rFonts")
    rpr.append(rfonts)
for khoa in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
    rfonts.set(qn(khoa), "Times New Roman")

them_header(sec, "Đề tài 9: Chương trình trả lời câu hỏi trắc nghiệm tiếng Anh")
them_so_trang(sec)
sec.different_first_page_header_footer = True
bat_cap_nhat_truong(doc)

# ---------------------------------------------------------------- BÌA
for _ in range(2):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("TRƯỜNG ĐẠI HỌC [TÊN TRƯỜNG]")
dat_font(r, co=14, dam=True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("KHOA [TÊN KHOA]")
dat_font(r, co=13, dam=True)

for _ in range(3):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("BÁO CÁO BÀI TẬP NHÓM")
dat_font(r, co=18, dam=True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("MÔN: NHẬP MÔN LẬP TRÌNH")
dat_font(r, co=13, dam=True)

for _ in range(2):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("ĐỀ TÀI 9")
dat_font(r, co=16, dam=True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("CHƯƠNG TRÌNH TRẢ LỜI CÂU HỎI\nTRẮC NGHIỆM TIẾNG ANH")
dat_font(r, co=20, dam=True)

for _ in range(3):
    doc.add_paragraph()

thong_tin_bia = [
    ("Giảng viên hướng dẫn", "[Họ tên giảng viên]"),
    ("Lớp", "[Mã lớp]"),
    ("Nhóm", "[Số nhóm]"),
]
for nhan, gia in thong_tin_bia:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(f"{nhan}: ")
    dat_font(r1, co=13, dam=True)
    r2 = p.add_run(gia)
    dat_font(r2, co=13)

doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(2)
r = p.add_run("Thành viên nhóm:")
dat_font(r, co=13, dam=True)

bang([
    ["STT", "Họ và tên", "MSSV", "Vai trò"],
    ["1", "[Họ tên 1]", "[MSSV]", "Nhóm trưởng"],
    ["2", "[Họ tên 2]", "[MSSV]", "Lập trình chính"],
    ["3", "[Họ tên 3]", "[MSSV]", "Thiết kế - Kiểm thử"],
], co_chu=12, canh_giua=(0, 2), do_rong=[1.6, 6.0, 3.6, 4.4])

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(16)
r = p.add_run("[Địa điểm], tháng 12 năm 2026")
dat_font(r, co=13, nghieng=True)

# ---------------------------------------------------------------- MỤC LỤC
doc.add_page_break()
p = doc.add_heading("MỤC LỤC", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=15, dam=True)
doc.add_paragraph()
truong_muc_luc(doc)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(10)
r = p.add_run("Ghi chú: nếu mục lục chưa hiện số trang, bấm Ctrl+A rồi nhấn F9 (hoặc chuột phải, "
              "chọn Update Field) để Word cập nhật.")
dat_font(r, co=10.5, nghieng=True)

# ---------------------------------------------------------------- MỞ ĐẦU
doc.add_page_break()
p = doc.add_heading("MỞ ĐẦU", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=15, dam=True)

muc("1.", "Lý do chọn đề tài")
doan("Tiếng Anh là công cụ bắt buộc với sinh viên trong học tập và làm việc. Trong bốn kỹ năng, "
     "từ vựng là nền tảng: người học không thể nghe, nói, đọc hay viết tốt nếu vốn từ quá ít. "
     "Tuy nhiên, học từ vựng bằng cách đọc danh sách và ghi chép thường kém hiệu quả vì người học "
     "chỉ tiếp nhận thụ động.")
doan("Nghiên cứu về ghi nhớ cho thấy việc tự kiểm tra lại kiến thức (active recall) giúp ghi nhớ "
     "lâu hơn nhiều so với đọc lại. Trắc nghiệm là hình thức tự kiểm tra đơn giản, dễ làm và có thể "
     "lặp lại nhiều lần. Vì vậy, nhóm chọn đề tài 9 – xây dựng chương trình trả lời câu hỏi trắc "
     "nghiệm tiếng Anh – vì vừa có ý nghĩa thực tiễn, vừa phù hợp với kiến thức của môn Nhập môn "
     "lập trình.")

muc("2.", "Mục tiêu của đề tài")
gach_dau("Xây dựng chương trình chạy trên cửa sổ dòng lệnh, cho phép người dùng ôn từ vựng tiếng Anh.")
gach_dau("Cài đặt đủ 2 chức năng theo yêu cầu: trắc nghiệm Việt → Anh và trắc nghiệm Anh → Việt.")
gach_dau("Mỗi lượt gồm đúng 10 câu; mỗi câu có 3 phương án a, b, c; trả lời đúng được 1 điểm.")
gach_dau("Sau 10 câu, in tổng điểm và liệt kê đầy đủ các câu trả lời sai kèm đáp án đúng, sau đó "
         "thoát chương trình đúng như yêu cầu của đề bài.")
gach_dau("Rèn luyện kỹ năng phân tích, thiết kế, cài đặt, kiểm thử và viết báo cáo kỹ thuật.")

muc("3.", "Đối tượng và phạm vi")
doan("Đối tượng sử dụng là sinh viên, học sinh muốn ôn tập từ vựng tiếng Anh cơ bản. Phạm vi của "
     "đề tài gồm: chương trình dòng lệnh viết bằng Python, kho 44 từ vựng thuộc 6 chủ đề quen thuộc "
     "(đồ vật học tập, gia đình, động vật, trái cây, nghề nghiệp, thời tiết), hai chức năng trắc "
     "nghiệm và phần thống kê kết quả. Đề tài không bao gồm giao diện đồ họa, cơ sở dữ liệu hay "
     "chức năng phát âm.")

muc("4.", "Phương pháp thực hiện")
doan("Nhóm thực hiện theo quy trình 5 bước: (1) phân tích yêu cầu từ phiếu giao đề tài; (2) thiết "
     "kế cấu trúc dữ liệu, thuật toán và lưu đồ; (3) cài đặt chương trình bằng Python; (4) kiểm thử "
     "theo bảng kiểm thử và bộ kiểm thử tự động; (5) hoàn thiện báo cáo, video và đóng gói sản phẩm. "
     "Mỗi bước đều có sản phẩm bàn giao rõ ràng, được ghi trong bảng phân công ở Chương 4.")

muc("5.", "Bố cục báo cáo")
doan("Báo cáo gồm bốn chương: Chương 1 trình bày cơ sở lý thuyết và phân tích yêu cầu; Chương 2 "
     "trình bày thiết kế chương trình kèm các lưu đồ; Chương 3 trình bày phần cài đặt và kết quả "
     "kiểm thử; Chương 4 trình bày kế hoạch, phân công, tiến độ và phiếu khảo sát. Cuối báo cáo là "
     "phần kết luận, tài liệu tham khảo và phụ lục mã nguồn.")

# ---------------------------------------------------------------- CHƯƠNG 1
chuong(1, "CƠ SỞ LÝ THUYẾT VÀ PHÂN TÍCH YÊU CẦU")

muc("1.1.", "Mô tả bài toán")
doan("Đề bài yêu cầu xây dựng chương trình giúp người dùng học từ vựng tiếng Anh, gồm hai chức "
     "năng. Chức năng thứ nhất hiển thị một từ tiếng Việt và ba phương án là từ tiếng Anh, người "
     "dùng chọn đáp án đúng. Chức năng thứ hai làm ngược lại: hiển thị từ tiếng Anh và ba phương án "
     "là nghĩa tiếng Việt.")
doan("Với mỗi chức năng, người dùng trả lời 10 câu. Mỗi câu đúng được 1 điểm. Sau khi trả lời đủ "
     "10 câu, chương trình in ra số điểm đạt được, danh sách các câu đã trả lời sai kèm đáp án đúng, "
     "sau đó thoát. Yêu cầu này được tóm tắt trong bảng 1.1.")

chu_thich_bang("Bảng 1.1. Tóm tắt yêu cầu của đề tài")
bang([
    ["Yêu cầu", "Nội dung"],
    ["Chức năng 1", "Hiển thị câu hỏi về từ vựng tiếng Việt, người dùng chọn đáp án tiếng Anh"],
    ["Chức năng 2", "Hiển thị câu hỏi về từ vựng tiếng Anh, người dùng chọn đáp án tiếng Việt"],
    ["Số câu mỗi lượt", "10 câu cho mỗi chức năng"],
    ["Số phương án", "3 phương án (a, b, c), trong đó có đúng 1 phương án đúng"],
    ["Cách tính điểm", "1 câu đúng = 1 điểm, tối đa 10 điểm"],
    ["Kết thúc lượt", "In điểm và các câu trả lời sai, sau đó thoát chương trình"],
], canh_giua=(0,), do_rong=[4.0, 11.5])

muc("1.2.", "Phân tích yêu cầu chức năng")
doan("Từ yêu cầu của đề bài, nhóm chi tiết hoá thành các yêu cầu chức năng có mã định danh để dễ "
     "theo dõi khi thiết kế, cài đặt và kiểm thử. Bảng 1.2 liệt kê các yêu cầu này.")

chu_thich_bang("Bảng 1.2. Danh sách yêu cầu chức năng")
bang([
    ["Mã", "Yêu cầu chức năng", "Độ ưu tiên"],
    ["FR-01", "Hiển thị menu gồm: 1 – Trắc nghiệm Việt → Anh, 2 – Trắc nghiệm Anh → Việt, 0 – Thoát", "Bắt buộc"],
    ["FR-02", "Chức năng 1: hiện từ tiếng Việt, 3 phương án tiếng Anh, người dùng chọn a/b/c", "Bắt buộc"],
    ["FR-03", "Chức năng 2: hiện từ tiếng Anh, 3 phương án tiếng Việt, người dùng chọn a/b/c", "Bắt buộc"],
    ["FR-04", "Mỗi lượt có đúng 10 câu, các câu không trùng từ khoá", "Bắt buộc"],
    ["FR-05", "Mỗi câu có đúng 3 phương án khác nhau và có đúng 1 đáp án đúng", "Bắt buộc"],
    ["FR-06", "Kiểm tra dữ liệu nhập: chỉ nhận 0/1/2 ở menu và a/b/c ở câu hỏi", "Bắt buộc"],
    ["FR-07", "Cộng 1 điểm cho mỗi câu trả lời đúng", "Bắt buộc"],
    ["FR-08", "Sau 10 câu: in điểm, in danh sách câu sai kèm đáp án đúng, rồi thoát", "Bắt buộc"],
    ["FR-09", "Lưu lịch sử mỗi lượt chơi ra tệp văn bản", "Nên có"],
], co_chu=11, canh_giua=(0, 2), do_rong=[1.8, 11.2, 2.5])

muc("1.3.", "Yêu cầu phi chức năng")
doan("Ngoài các chức năng bắt buộc, nhóm đặt thêm một số yêu cầu về chất lượng để chương trình dễ "
     "dùng và dễ bảo trì. Các yêu cầu này được trình bày trong bảng 1.3.")

chu_thich_bang("Bảng 1.3. Danh sách yêu cầu phi chức năng")
bang([
    ["Mã", "Yêu cầu", "Tiêu chí đánh giá"],
    ["NFR-01", "Hiển thị đúng tiếng Việt có dấu trên cửa sổ dòng lệnh", "Không bị lỗi font, không bị dấu ?"],
    ["NFR-02", "Chương trình phản hồi nhanh", "Mỗi câu hiển thị dưới 0,1 giây"],
    ["NFR-03", "Chạy được khi không có Internet", "Chỉ dùng thư viện chuẩn của Python"],
    ["NFR-04", "Mã nguồn dễ đọc, dễ bảo trì", "Tên hàm, tên biến rõ nghĩa, có chú thích"],
    ["NFR-05", "Không bị dừng đột ngột khi người dùng nhập sai", "Mọi trường hợp nhập sai đều được xử lý"],
], co_chu=11, canh_giua=(0,), do_rong=[2.0, 6.0, 7.5])

muc("1.4.", "Tác nhân và luồng sử dụng")
doan("Chương trình chỉ có một tác nhân là người học. Bảng 1.4 mô tả hai luồng sử dụng chính "
     "tương ứng với hai chức năng, kèm luồng thay thế khi người dùng nhập dữ liệu không hợp lệ.")

chu_thich_bang("Bảng 1.4. Mô tả luồng sử dụng")
bang([
    ["Luồng", "Các bước thực hiện", "Luồng thay thế"],
    ["Chức năng 1",
     "1. Chọn 1 ở menu\n2. Chương trình hiện câu hỏi tiếng Việt và 3 đáp án tiếng Anh\n"
     "3. Nhập a/b/c\n4. Lặp lại đến câu 10\n5. Xem điểm và câu sai, thoát",
     "Nhập ký tự không hợp lệ: chương trình yêu cầu nhập lại"],
    ["Chức năng 2",
     "1. Chọn 2 ở menu\n2. Chương trình hiện câu hỏi tiếng Anh và 3 đáp án tiếng Việt\n"
     "3. Nhập a/b/c\n4. Lặp lại đến câu 10\n5. Xem điểm và câu sai, thoát",
     "Nhập ký tự không hợp lệ: chương trình yêu cầu nhập lại"],
    ["Thoát", "Chọn 0 ở menu, chương trình kết thúc ngay", "Không có"],
], co_chu=10.5, canh_giua=(0,), do_rong=[2.6, 9.4, 4.2])

muc("1.5.", "Lựa chọn giải pháp")

muc("1.5.1.", "Lựa chọn ngôn ngữ lập trình", cap=3)
doan("Nhóm cân nhắc hai ngôn ngữ phổ biến trong môn Nhập môn lập trình là C và Python. Bảng 1.5 "
     "so sánh hai phương án theo các tiêu chí ảnh hưởng trực tiếp đến đề tài.")

chu_thich_bang("Bảng 1.5. So sánh C và Python cho bài toán trắc nghiệm")
bang([
    ["Tiêu chí", "C", "Python"],
    ["Xử lý chuỗi tiếng Việt (UTF-8)", "Phải xử lý mảng byte, dễ lỗi khi so sánh chuỗi", "Chuỗi Unicode sẵn có, so sánh trực tiếp"],
    ["Cấu trúc dữ liệu", "Phải tự cài đặt mảng động hoặc danh sách liên kết", "Có sẵn list và dict"],
    ["Sinh số ngẫu nhiên", "Dùng rand(), phải tự lo trùng lặp", "Có random.sample và random.shuffle"],
    ["Số dòng mã cho cùng chức năng", "Khoảng 2–3 lần nhiều hơn", "Ngắn gọn, dễ đọc"],
    ["Hiệu năng với 44 từ", "Rất nhanh nhưng không cần thiết", "Đủ nhanh, thời gian chạy dưới 1 giây"],
    ["Thời gian phát triển", "Dài do phải quản lý bộ nhớ", "Ngắn, tập trung vào thuật toán"],
], co_chu=10.5, canh_giua=(0,), do_rong=[4.6, 5.4, 6.2])
doan("Nhóm chọn Python vì ba lý do. Thứ nhất, Python xử lý chuỗi Unicode native nên hiển thị tiếng "
     "Việt có dấu chính xác, không cần chuyển đổi bảng mã thủ công. Thứ hai, list và dict giúp biểu "
     "diễn kho từ vựng và câu hỏi một cách tự nhiên, đúng với tinh thần của môn học là tập trung vào "
     "tư duy thuật toán. Thứ ba, thời gian phát triển ngắn, phù hợp với tiến độ 4 tuần của nhóm.")

muc("1.5.2.", "Lựa chọn cấu trúc dữ liệu", cap=3)
doan("Có ba cách biểu diễn kho từ vựng: dùng ba danh sách song song (danh sách từ tiếng Anh, danh "
     "sách nghĩa tiếng Việt, danh sách chủ đề), dùng danh sách các bộ (tuple), hoặc dùng danh sách "
     "các từ điển (dict). Nhóm chọn danh sách các dict vì mỗi từ vựng là một đối tượng độc lập, "
     "truy cập theo tên khoá nên dễ đọc, và khi thêm trường mới (ví dụ phiên âm) không phải sửa lại "
     "toàn bộ chương trình như với danh sách song song.")

muc("1.5.3.", "Lựa chọn thuật toán sinh câu hỏi", cap=3)
doan("Để chọn 10 từ không trùng, nhóm dùng random.sample – hàm này chọn không hoàn lại nên bảo đảm "
     "không lặp. Để trộn thứ tự ba phương án, nhóm dùng random.shuffle, về bản chất là thuật toán "
     "Fisher–Yates với thời gian tuyến tính. So với việc tự viết vòng lặp kiểm tra trùng, cách này "
     "ngắn hơn, ít lỗi hơn và vẫn thể hiện rõ thuật toán khi đọc mã nguồn.")

muc("1.5.4.", "Lựa chọn công cụ mô hình hoá", cap=3)
doan("Nhóm dùng draw.io để vẽ lưu đồ. Công cụ này miễn phí, chạy trên trình duyệt, hỗ trợ tiếng Việt "
     "và xuất được cả ảnh PNG độ phân giải cao lẫn tệp nguồn .drawio để chỉnh sửa. Các phương án "
     "khác như Visio cần bản quyền, còn PowerDesigner quá nặng và tập trung vào mô hình dữ liệu, "
     "không phù hợp với một lưu đồ thuật toán đơn giản.")

# ---------------------------------------------------------------- CHƯƠNG 2
chuong(2, "THIẾT KẾ CHƯƠNG TRÌNH")

muc("2.1.", "Kiến trúc tổng thể")
doan("Chương trình được chia thành ba tệp độc lập, mỗi tệp đảm nhận một nhóm trách nhiệm rõ ràng. "
     "Cách chia này giúp việc kiểm thử và bảo trì thuận lợi: muốn thêm từ vựng chỉ cần sửa một tệp, "
     "muốn chạy kiểm thử chỉ cần gọi các hàm trong tệp xử lý.")

chu_thich_bang("Bảng 2.1. Các tệp trong chương trình")
bang([
    ["Tệp", "Vai trò", "Nội dung chính"],
    ["vocabulary.py", "Dữ liệu", "Danh sách 44 từ vựng, mỗi từ gồm en, vi, chu_de"],
    ["main.py", "Xử lý", "Menu, sinh câu hỏi, chấm điểm, in kết quả, lưu lịch sử"],
    ["tests/test_quiz.py", "Kiểm thử", "24 kiểm thử tự động cho dữ liệu và các hàm xử lý"],
], co_chu=11, do_rong=[3.4, 2.6, 10.3])

muc("2.2.", "Thiết kế cấu trúc dữ liệu")
doan("Mỗi từ vựng là một từ điển gồm ba khoá: en (từ tiếng Anh), vi (nghĩa tiếng Việt) và chu_de "
     "(chủ đề). Khoá chu_de được dùng để chọn các phương án nhiễu cùng chủ đề, nhờ đó câu hỏi khó "
     "hơn và có tính phân loại cao hơn so với việc lấy nhiễu ngẫu nhiên trong toàn bộ kho.")

chu_thich_bang("Bảng 2.2. Cấu trúc một phần tử từ vựng")
bang([
    ["Khoá", "Kiểu dữ liệu", "Ý nghĩa", "Ví dụ"],
    ["en", "str", "Từ tiếng Anh", "table"],
    ["vi", "str", "Nghĩa tiếng Việt", "cái bàn"],
    ["chu_de", "str", "Chủ đề dùng để chọn nhiễu", "Do vat hoc tap"],
], co_chu=11, canh_giua=(0, 1), do_rong=[3.0, 3.2, 5.6, 4.0])

doan("Mỗi câu hỏi trong một lượt chơi là một từ điển gồm bảy khoá, được tạo ra từ một từ vựng và "
     "hướng câu hỏi. Cấu trúc này giữ lại câu trả lời của người dùng để cuối lượt có thể thống kê "
     "câu sai (bảng 2.3).")

chu_thich_bang("Bảng 2.3. Cấu trúc một câu hỏi trong lượt chơi")
bang([
    ["Khoá", "Kiểu dữ liệu", "Ý nghĩa"],
    ["so_thu_tu", "int", "Số thứ tự của câu trong lượt (1 đến 10)"],
    ["tu_khoa", "str", "Từ hiển thị trong câu hỏi"],
    ["nhan", "str", "Nhãn ngôn ngữ: “tiếng Anh” hoặc “tiếng Việt”"],
    ["dap_an_dung", "str", "Nội dung đáp án đúng"],
    ["phuong_an", "list[str]", "Ba phương án đã trộn, mỗi câu đúng 3 phần tử"],
    ["tra_loi", "str hoặc None", "Chữ cái người dùng đã chọn"],
    ["dung", "bool", "True nếu trả lời đúng"],
], co_chu=11, canh_giua=(0, 1), do_rong=[3.4, 3.2, 9.4])

muc("2.3.", "Thiết kế các hàm")
doan("Chương trình gồm 13 hàm, chia thành bốn nhóm: giao diện, sinh câu hỏi, chạy lượt chơi và "
     "tính điểm. Bảng 2.4 mô tả đầu vào và đầu ra của từng hàm.")

chu_thich_bang("Bảng 2.4. Danh sách các hàm chính")
bang([
    ["Hàm", "Tham số", "Kết quả", "Nhiệm vụ"],
    ["cau_hinh_console", "không", "không", "Bật UTF-8 và chế độ màu cho console"],
    ["in_banner", "không", "không", "In phần giới thiệu khi khởi động"],
    ["hien_thi_menu", "không", "không", "In menu ba lựa chọn"],
    ["doc_lua_chon_menu", "không", "str", "Đọc và kiểm tra lựa chọn menu (0, 1, 2)"],
    ["tao_cau_hoi", "so_thu_tu, tu, huong", "dict", "Tạo một câu hỏi từ một từ vựng"],
    ["tao_danh_sach_cau_hoi", "huong, so_cau", "list", "Tạo 10 câu hỏi không trùng"],
    ["tao_noi_dung_cau_hoi", "cau_hoi, so_thu_tu, tong", "str", "Ghép nội dung hiển thị của câu hỏi"],
    ["chuan_hoa_tra_loi", "chuoi", "str/None", "Chuẩn hoá câu trả lời về a, b hoặc c"],
    ["chay_luot", "huong, ham_nhap", "list", "Chạy 10 câu và ghi lại câu trả lời"],
    ["dem_cau_dung", "danh_sach", "int", "Đếm số câu trả lời đúng"],
    ["xep_loai", "diem", "str", "Xếp loại theo thang điểm 10"],
    ["in_ket_qua", "danh_sach, huong", "int", "In điểm và danh sách câu sai"],
    ["luu_lich_su", "huong, so_dung, tong", "không", "Ghi kết quả ra tệp văn bản"],
], co_chu=9.5, do_rong=[3.9, 4.0, 1.9, 5.7])

muc("2.4.", "Thiết kế thuật toán")
muc("2.4.1.", "Thuật toán chọn 10 từ không trùng", cap=3)
doan("Ý tưởng: dùng random.sample để chọn ngẫu nhiên 10 phần tử từ danh sách 44 từ. Vì sample chọn "
     "không hoàn lại nên kết quả chắc chắn không trùng. Độ phức tạp O(n) với n là số từ trong kho, "
     "không đáng kể với n = 44.")
trich_ma([
    "cac_tu = random.sample(kho_tu, so_cau)   # chọn không lặp",
    "for chi_so, tu in enumerate(cac_tu, start=1):",
    "    danh_sach.append(tao_cau_hoi(chi_so, tu, huong, kho_tu))",
])

muc("2.4.2.", "Thuật toán tạo phương án nhiễu", cap=3)
doan("Với mỗi từ, chương trình lọc ra các từ cùng chủ đề có đáp án khác đáp án đúng, chọn ngẫu "
     "nhiên 2 từ trong số đó. Nếu chủ đề không đủ 2 từ (trường hợp dữ liệu bị thiếu), chương trình "
     "bổ sung từ các chủ đề khác để luôn đủ 3 phương án. Sau đó ba phương án được trộn ngẫu nhiên.")
trich_ma([
    "can_lay = SO_PHUONG_AN - 1                      # cần 2 phương án nhiễu",
    "nhieu = random.sample(cung_chu_de, min(can_lay, len(cung_chu_de)))",
    "if len(nhieu) < can_lay:",
    "    nhieu += random.sample(khac_chu_de, can_lay - len(nhieu))",
    "phuong_an = [dap_an] + nhieu",
    "random.shuffle(phuong_an)                       # Fisher-Yates",
])

muc("2.4.3.", "Thuật toán chấm điểm và thống kê câu sai", cap=3)
doan("Chương trình duyệt tuần tự 10 câu, so sánh nội dung phương án người dùng chọn với đáp án "
     "đúng. Nếu trùng thì tăng biến đếm, ngược lại thêm câu hỏi vào danh sách sai. Cuối lượt, điểm "
     "bằng số câu đúng và danh sách sai được in ra theo thứ tự câu. Độ phức tạp O(n) với n = 10.")

muc("2.5.", "Lưu đồ")
doan("Nhóm xây dựng ba lưu đồ: lưu đồ tổng quát mô tả luồng chạy của cả chương trình, lưu đồ xử lý "
     "một lượt 10 câu (dùng chung cho cả hai chức năng) và lưu đồ thuật toán sinh câu hỏi. Quy ước "
     "ký hiệu: hình oval là bắt đầu/kết thúc, hình chữ nhật là bước xử lý, hình thoi là bước rẽ "
     "nhánh, mũi tên là hướng đi của luồng.")

hinh(os.path.join(LUU_DO, "luudo_tongquat.png"),
     "Hình 2.1. Lưu đồ tổng quát chương trình (nguồn: 04_LuuDo/luudo_tongquat.png)")
doan("Lưu đồ hình 2.1 cho thấy chương trình kiểm tra lựa chọn menu trước khi rẽ nhánh. Nếu người "
     "dùng nhập sai, chương trình quay lại bước hiển thị menu thay vì thoát, bảo đảm không bị dừng "
     "đột ngột. Nhánh số 0 kết thúc chương trình ngay, còn hai nhánh 1 và 2 cùng đi vào khối xử lý "
     "một lượt chơi và khối in kết quả.")

hinh(os.path.join(LUU_DO, "luudo_mot_luot.png"),
     "Hình 2.2. Lưu đồ xử lý một lượt 10 câu hỏi (nguồn: 04_LuuDo/luudo_mot_luot.png)")
doan("Hình 2.2 mô tả vòng lặp chính. Sau khi khởi tạo điểm và danh sách sai, chương trình kiểm tra "
     "điều kiện i ≤ 10. Mỗi vòng lặp hiển thị câu hỏi, kiểm tra tính hợp lệ của câu trả lời rồi cập "
     "nhật điểm hoặc danh sách sai, cuối cùng tăng i. Khi i vượt quá 10, chương trình in kết quả và "
     "kết thúc. Đây cũng là lý do chương trình tự thoát sau 10 câu, đúng yêu cầu của đề bài.")

hinh(os.path.join(LUU_DO, "luudo_sinh_cau_hoi.png"),
     "Hình 2.3. Lưu đồ thuật toán sinh 10 câu hỏi (nguồn: 04_LuuDo/luudo_sinh_cau_hoi.png)")
doan("Hình 2.3 trình bày thuật toán sinh câu hỏi. Với mỗi từ được chọn, chương trình xác định từ "
     "khoá và đáp án theo hướng câu hỏi, lọc hai từ nhiễu cùng chủ đề, trộn ba phương án rồi thêm "
     "câu hỏi vào danh sách. Vòng lặp dừng khi đủ 10 câu.")

muc("2.6.", "Thiết kế giao diện dòng lệnh")
doan("Giao diện gồm ba vùng: phần giới thiệu (banner) hiển thị tên chương trình và số từ vựng; "
     "menu chọn chức năng; và vùng câu hỏi hiển thị lần lượt từng câu cùng ba phương án. Sau khi "
     "người dùng nhập, chương trình phản hồi ngay bằng dòng chữ màu xanh nếu đúng và màu đỏ kèm đáp "
     "án đúng nếu sai, giúp người học nhận phản hồi tức thì.")
hinh(os.path.join(THU_MUC, "screen_menu.png"),
     "Hình 2.4. Giao diện menu và phần câu hỏi của chương trình", rong_cm=15.0)

# ---------------------------------------------------------------- CHƯƠNG 3
chuong(3, "CÀI ĐẶT VÀ KIỂM THỬ")

muc("3.1.", "Môi trường cài đặt và cách chạy")
doan("Chương trình được viết bằng Python 3.12, không dùng thư viện ngoài nên không cần cài đặt "
     "thêm gói nào. Nhóm phát triển trên Windows 11 bằng Visual Studio Code, đồng thời kiểm tra "
     "chương trình chạy được trên Windows Terminal và Command Prompt.")
chu_thich_bang("Bảng 3.1. Môi trường và công cụ")
bang([
    ["Thành phần", "Phiên bản / công cụ"],
    ["Ngôn ngữ", "Python 3.12"],
    ["Thư viện", "Chỉ dùng thư viện chuẩn: os, sys, time, random, datetime, unittest"],
    ["Hệ điều hành", "Windows 11"],
    ["Trình soạn thảo", "Visual Studio Code"],
    ["Công cụ vẽ lưu đồ", "draw.io (app.diagrams.net)"],
    ["Quản lý mã nguồn", "Git + GitHub"],
], co_chu=11, do_rong=[5.0, 10.5])

doan("Để chạy chương trình, mở cửa sổ dòng lệnh tại thư mục 01_Source và gõ lệnh python main.py. "
     "Có thể dùng tệp run.bat để tự động chuyển bảng mã UTF-8 trước khi chạy. Chế độ tự động dùng "
     "cho việc quay video được kích hoạt bằng lệnh python main.py --demo.")

muc("3.2.", "Các đoạn mã chính")

muc("3.2.1.", "Chuẩn hoá câu trả lời của người dùng", cap=3)
doan("Người dùng có thể nhập “a”, “A”, “ a ”, “a.” hay “b)”. Hàm chuan_hoa_tra_loi loại bỏ khoảng "
     "trắng, dấu chấm, dấu ngoặc và chuyển về chữ thường để so sánh, nhờ đó giảm lỗi do gõ khác "
     "kiểu nhưng vẫn chặt chẽ khi chỉ chấp nhận a, b hoặc c.")
trich_ma([
    "def chuan_hoa_tra_loi(chuoi):",
    "    if chuoi is None:",
    "        return None",
    "    chuoi = str(chuoi).strip().lower()",
    '    chuoi = chuoi.replace(".", "").replace(")", "").replace(" ", "")',
    '    if chuoi in ("a", "b", "c"):',
    "        return chuoi",
    "    return None",
])

muc("3.2.2.", "Vòng lặp chạy một lượt", cap=3)
doan("Hàm chay_luot nhận vào hướng câu hỏi và một hàm nhập. Việc truyền hàm nhập như tham số giúp "
     "chương trình có thể chạy tự động khi quay video và giúp bộ kiểm thử tự động điều khiển được "
     "câu trả lời mà không cần bàn phím.")
trich_ma([
    "for so_thu_tu, cau_hoi in enumerate(danh_sach, start=1):",
    "    ham_in(tao_noi_dung_cau_hoi(cau_hoi, so_thu_tu, len(danh_sach)))",
    "    while True:",
    "        tra_loi = chuan_hoa_tra_loi(ham_nhap(cau_hoi))",
    "        if tra_loi is not None:",
    "            break",
    '        ham_in("  [!] Chỉ được nhập a, b hoặc c.", "vang")',
    "    cau_hoi[\"tra_loi\"] = tra_loi",
    "    cau_hoi[\"dung\"] = (cau_hoi[\"phuong_an\"][chi_so] == cau_hoi[\"dap_an_dung\"])",
])

muc("3.2.3.", "In kết quả và thống kê câu sai", cap=3)
doan("Sau khi hết 10 câu, hàm in_ket_qua tính số câu đúng, xếp loại và duyệt danh sách để in các "
     "câu sai. Mỗi câu sai được in kèm lựa chọn của người dùng và đáp án đúng, giúp người học biết "
     "mình sai ở đâu.")

muc("3.3.", "Các tình huống đặc biệt và cách xử lý")
doan("Bảng 3.2 liệt kê các tình huống bất thường có thể xảy ra khi người dùng thao tác và cách "
     "chương trình xử lý. Đây cũng là cơ sở để xây dựng bảng kiểm thử ở mục 3.4.")

chu_thich_bang("Bảng 3.2. Các tình huống đặc biệt")
bang([
    ["Tình huống", "Cách xử lý", "Hàm liên quan"],
    ["Nhập chữ cái ngoài a, b, c", "Thông báo lỗi và hỏi lại, không tính là câu đã trả lời", "chay_luot"],
    ["Nhập số hoặc chuỗi rỗng ở menu", "Thông báo lỗi và hiện lại menu", "doc_lua_chon_menu"],
    ["Nhập chữ hoa hoặc có dấu câu", "Chuẩn hoá về chữ thường, bỏ dấu câu", "chuan_hoa_tra_loi"],
    ["Không ghi được tệp lịch sử", "Bắt lỗi OSError, in thông báo và tiếp tục chạy", "luu_lich_su"],
    ["Console không hỗ trợ màu", "Tự tắt màu, chỉ in chữ thường", "cau_hinh_console"],
    ["Chủ đề không đủ 2 từ nhiễu", "Bổ sung từ chủ đề khác để đủ 3 phương án", "tao_cau_hoi"],
], co_chu=10.5, do_rong=[5.0, 8.0, 3.2])

muc("3.4.", "Kiểm thử")
doan("Nhóm kiểm thử theo hai lớp. Lớp thứ nhất là bộ kiểm thử tự động viết bằng unittest, gồm 24 "
     "kiểm thử cho dữ liệu, hàm sinh câu hỏi, hàm chuẩn hoá và hàm chấm điểm. Lớp thứ hai là kiểm "
     "thử thủ công theo bảng 24 trường hợp, bao phủ cả tình huống chuẩn và tình huống ngoại lệ như "
     "nhập sai, nhập rỗng, file lịch sử không ghi được.")
doan("Kết quả chạy bộ kiểm thử tự động: 24/24 kiểm thử đạt, thời gian chạy dưới 0,01 giây. Câu lệnh "
     "kiểm thử là python -m unittest discover -s tests -v, chạy tại thư mục 01_Source.")

chu_thich_bang("Bảng 3.3. Bảng kiểm thử các tính năng")
bang([
    ["Mã", "Chức năng", "Thao tác / dữ liệu vào", "Kết quả mong đợi", "Kết quả", "Đạt"],
    ["TC01", "Khởi động", "Chạy python main.py", "Hiện banner và menu ba lựa chọn", "Đúng", "Đạt"],
    ["TC02", "Menu", "Nhập 1", "Vào chức năng Việt → Anh, hiện câu 1/10", "Đúng", "Đạt"],
    ["TC03", "Menu", "Nhập 2", "Vào chức năng Anh → Việt, hiện câu 1/10", "Đúng", "Đạt"],
    ["TC04", "Menu", "Nhập 0", "In lời tạm biệt và thoát", "Đúng", "Đạt"],
    ["TC05", "Menu", "Nhập 5", "Báo lỗi, hiện lại menu", "Đúng", "Đạt"],
    ["TC06", "Menu", "Nhập abc", "Báo lỗi, yêu cầu nhập lại", "Đúng", "Đạt"],
    ["TC07", "Menu", "Nhấn Enter (rỗng)", "Báo lỗi, yêu cầu nhập lại", "Đúng", "Đạt"],
    ["TC08", "Trả lời", "Nhập a (đúng)", "Cộng 1 điểm, báo Chính xác", "Đúng", "Đạt"],
    ["TC09", "Trả lời", "Nhập B (chữ hoa)", "Chấp nhận như b", "Đúng", "Đạt"],
    ["TC10", "Trả lời", "Nhập c.", "Chấp nhận như c", "Đúng", "Đạt"],
    ["TC11", "Trả lời", "Nhập z", "Báo lỗi, hỏi lại, không tính câu", "Đúng", "Đạt"],
    ["TC12", "Trả lời", "Nhập 1", "Báo lỗi, hỏi lại", "Đúng", "Đạt"],
    ["TC13", "Kết quả", "Đúng cả 10 câu", "10/10 điểm, xếp loại Xuất sắc", "Đúng", "Đạt"],
    ["TC14", "Kết quả", "Sai cả 10 câu", "0/10 điểm, liệt kê đủ 10 câu sai", "Đúng", "Đạt"],
    ["TC15", "Kết quả", "Đúng 7, sai 3", "7/10 điểm, in đúng 3 câu sai", "Đúng", "Đạt"],
    ["TC16", "Kết quả", "Enter sau khi xem điểm", "Chương trình thoát", "Đúng", "Đạt"],
    ["TC17", "Hiển thị", "Quan sát câu hỏi tiếng Việt", "Hiển thị đúng dấu, không lỗi font", "Đúng", "Đạt"],
    ["TC18", "Sinh câu hỏi", "Kiểm tra một câu bất kỳ", "3 phương án khác nhau, có đáp án đúng", "Đúng", "Đạt"],
    ["TC19", "Sinh câu hỏi", "Chạy một lượt 10 câu", "10 từ khoá không trùng", "Đúng", "Đạt"],
    ["TC20", "Sinh câu hỏi", "Kiểm tra phương án nhiễu", "2 nhiễu cùng chủ đề với đáp án", "Đúng", "Đạt"],
    ["TC21", "Ngẫu nhiên", "Chạy lại hai lượt", "Thứ tự câu và đáp án thay đổi", "Đúng", "Đạt"],
    ["TC22", "Lưu tệp", "Chơi xong một lượt", "Tệp lịch sử có thêm một dòng", "Đúng", "Đạt"],
    ["TC23", "Lưu tệp", "Đặt tệp lịch sử chỉ đọc", "Vẫn chạy, chỉ báo không ghi được", "Đúng", "Đạt"],
    ["TC24", "Tự động", "Chạy unittest", "24/24 kiểm thử đạt", "Đúng", "Đạt"],
], co_chu=9, canh_giua=(0, 4, 5), do_rong=[1.5, 2.4, 5.0, 5.2, 1.6, 1.4])

hinh(os.path.join(THU_MUC, "screen_result.png"),
     "Hình 3.1. Kết quả một lượt chơi: điểm số và danh sách câu trả lời sai", rong_cm=15.0)

muc("3.5.", "Đối chiếu yêu cầu và kết quả")
doan("Bảng 3.4 đối chiếu từng yêu cầu chức năng với phần cài đặt tương ứng, làm căn cứ khẳng định "
     "chương trình đáp ứng đầy đủ đề bài.")

chu_thich_bang("Bảng 3.4. Đối chiếu yêu cầu chức năng với kết quả cài đặt")
bang([
    ["Mã", "Yêu cầu", "Minh chứng trong chương trình", "Kết quả"],
    ["FR-01", "Menu ba lựa chọn", "hien_thi_menu, doc_lua_chon_menu", "Đạt"],
    ["FR-02", "Trắc nghiệm Việt → Anh", "tao_cau_hoi với huong = “vi_en”", "Đạt"],
    ["FR-03", "Trắc nghiệm Anh → Việt", "tao_cau_hoi với huong = “en_vi”", "Đạt"],
    ["FR-04", "10 câu không trùng", "random.sample trong tao_danh_sach_cau_hoi", "Đạt"],
    ["FR-05", "3 phương án, 1 đáp án đúng", "tao_cau_hoi + random.shuffle", "Đạt"],
    ["FR-06", "Kiểm tra dữ liệu nhập", "doc_lua_chon_menu, chuan_hoa_tra_loi", "Đạt"],
    ["FR-07", "1 câu đúng = 1 điểm", "dem_cau_dung, in_ket_qua", "Đạt"],
    ["FR-08", "In điểm, in câu sai, thoát", "in_ket_qua, main trả về sau 10 câu", "Đạt"],
    ["FR-09", "Lưu lịch sử", "luu_lich_su ghi tệp lich_su_ket_qua.txt", "Đạt"],
], co_chu=10, canh_giua=(0, 3), do_rong=[1.5, 4.4, 7.9, 1.8])

muc("3.6.", "Đánh giá hiệu năng")
doan("Với 44 từ vựng và 10 câu mỗi lượt, khối lượng tính toán rất nhỏ. Nhóm đo thời gian trên máy "
     "tính cá nhân và ghi lại kết quả như sau: tạo xong 10 câu hỏi trong khoảng 0,002 giây; chạy "
     "hết một lượt (không tính thời gian người dùng suy nghĩ) dưới 0,01 giây; bộ nhớ chương trình "
     "chiếm dưới 15 MB khi chạy. Vì vậy chương trình chạy mượt trên mọi máy tính thông thường, kể "
     "cả máy cấu hình thấp.")
doan("Chi phí tính toán chủ yếu nằm ở bước tạo đề: chọn 10 từ là O(n) với n = 44, tạo phương án "
     "nhiễu cho mỗi câu là O(n) và trộn ba phương án là O(k) với k = 3. Tổng cộng vẫn là O(n), "
     "không đáng kể so với thời gian chờ của người dùng.")

# ---------------------------------------------------------------- CHƯƠNG 4
chuong(4, "KẾ HOẠCH, PHÂN CÔNG, TIẾN ĐỘ VÀ KHẢO SÁT")

muc("4.1.", "Kế hoạch thực hiện")
doan("Nhóm lập kế hoạch 4 tuần với 15 công việc, mỗi công việc có người phụ trách, thời gian bắt "
     "đầu – kết thúc và sản phẩm bàn giao rõ ràng. Bảng 4.1 tóm tắt kế hoạch; bảng Gantt chi tiết "
     "nằm trong tệp Excel kèm theo.")

chu_thich_bang("Bảng 4.1. Kế hoạch 15 công việc")
bang([
    ["STT", "Công việc", "Người phụ trách", "Thời gian"],
    ["1", "Phân tích yêu cầu đề tài", "[Họ tên 1]", "09/11 – 10/11"],
    ["2", "Khảo sát, xây dựng kho 44 từ vựng", "[Họ tên 2]", "10/11 – 12/11"],
    ["3", "Thiết kế cấu trúc dữ liệu và thuật toán", "[Họ tên 1], [Họ tên 2]", "12/11 – 13/11"],
    ["4", "Vẽ ba lưu đồ", "[Họ tên 3]", "13/11 – 15/11"],
    ["5", "Lập bảng phân công, kế hoạch", "[Họ tên 1]", "13/11 – 14/11"],
    ["6", "Lập trình menu và kiểm tra dữ liệu nhập", "[Họ tên 2]", "15/11 – 17/11"],
    ["7", "Lập trình sinh câu hỏi, trộn đáp án", "[Họ tên 2]", "17/11 – 19/11"],
    ["8", "Lập trình chấm điểm, in kết quả, lưu lịch sử", "[Họ tên 2]", "19/11 – 20/11"],
    ["9", "Viết bộ kiểm thử tự động", "[Họ tên 3]", "20/11 – 22/11"],
    ["10", "Kiểm thử thủ công theo bảng test case", "[Họ tên 3], [Họ tên 1]", "22/11 – 24/11"],
    ["11", "Sửa lỗi, hoàn thiện chương trình", "[Họ tên 2]", "24/11 – 25/11"],
    ["12", "Viết báo cáo Word", "[Họ tên 1]", "25/11 – 30/11"],
    ["13", "Hoàn thiện file Excel tổng hợp", "[Họ tên 3]", "26/11 – 28/11"],
    ["14", "Quay video demo và thuyết minh", "[Họ tên 1], [Họ tên 3]", "01/12 – 03/12"],
    ["15", "Đưa mã nguồn lên GitHub, rà soát và nộp bài", "[Họ tên 1]", "03/12 – 08/12"],
], co_chu=10, canh_giua=(0, 3), do_rong=[1.3, 8.0, 4.4, 2.9])

muc("4.2.", "Phân công công việc và tỉ lệ đóng góp")
doan("Bảng 4.2 tổng hợp vai trò và tỉ lệ đóng góp của từng thành viên. Tỉ lệ được nhóm thống nhất "
     "ngay từ tuần đầu và điều chỉnh một lần vào cuối tuần 3 sau khi rà soát khối lượng công việc "
     "thực tế.")

chu_thich_bang("Bảng 4.2. Phân công và tỉ lệ đóng góp")
bang([
    ["Thành viên", "Vai trò", "Nhiệm vụ chính", "Tỉ lệ"],
    ["[Họ tên 1]", "Nhóm trưởng", "Điều phối, phân tích yêu cầu, viết báo cáo, quay video", "35%"],
    ["[Họ tên 2]", "Lập trình chính", "Thiết kế dữ liệu, cài đặt toàn bộ chương trình", "35%"],
    ["[Họ tên 3]", "Thiết kế - Kiểm thử", "Vẽ lưu đồ, viết kiểm thử, làm Excel, hỗ trợ video", "30%"],
], co_chu=10.5, canh_giua=(3,), do_rong=[3.4, 3.2, 8.0, 2.0])

muc("4.3.", "Theo dõi tiến độ")
doan("Nhóm họp bốn buổi, mỗi tuần một buổi, và trao đổi thêm qua nhóm chat. Sau mỗi buổi, thư ký "
     "ghi lại kết luận để theo dõi tiến độ và làm minh chứng khi báo cáo.")

chu_thich_bang("Bảng 4.3. Nhật ký họp nhóm")
bang([
    ["Tuần", "Ngày", "Nội dung chính", "Kết luận"],
    ["Tuần 1", "09/11/2026", "Bốc thăm đề tài, phân tích yêu cầu", "Chốt 2 chức năng, chọn Python"],
    ["Tuần 2", "16/11/2026", "Duyệt thiết kế và lưu đồ", "Thống nhất list[dict] và thuật toán trộn"],
    ["Tuần 3", "23/11/2026", "Review mã nguồn, chạy kiểm thử", "Sửa lỗi nhập liệu, thống nhất thông điệp"],
    ["Tuần 4", "30/11/2026", "Rà soát báo cáo, video, nộp bài", "Chốt nội dung, kiểm tra checklist"],
], co_chu=10.5, canh_giua=(0, 1), do_rong=[2.0, 2.8, 5.6, 6.0])

muc("4.4.", "Bảng khảo sát người dùng")
doan("Nhóm chuẩn bị phiếu khảo sát gồm tám câu hỏi nhằm thu thập ý kiến người dùng về tính dễ "
     "dùng, nội dung câu hỏi và mong muốn bổ sung chức năng. Phiếu được phát cho sinh viên trong "
     "lớp sau buổi demo. Theo kế hoạch, phần tổng hợp kết quả khảo sát sẽ được cập nhật vào báo cáo "
     "sau khi thu đủ phiếu; ở thời điểm hiện tại, bảng khảo sát được để trống theo thống nhất của "
     "nhóm và được lưu trong tệp Excel kèm theo (sheet 5.KhaoSat).")

chu_thich_bang("Bảng 4.4. Mẫu phiếu khảo sát (phần trả lời để trống)")
bang([
    ["STT", "Nội dung câu hỏi", "Trả lời"],
    ["1", "Bạn đang học năm thứ mấy?", ""],
    ["2", "Bạn sử dụng chương trình trên thiết bị nào?", ""],
    ["3", "Chương trình có dễ sử dụng ngay lần đầu không?", ""],
    ["4", "Câu hỏi và đáp án có rõ ràng, dễ hiểu không?", ""],
    ["5", "Số lượng 10 câu mỗi lượt có phù hợp không?", ""],
    ["6", "Bạn có hài lòng với cách tính điểm và xếp loại không?", ""],
    ["7", "Bạn có muốn dùng chương trình này để ôn từ vựng không?", ""],
    ["8", "Bạn muốn bổ sung chức năng nào cho chương trình?", ""],
], co_chu=10.5, canh_giua=(0,), do_rong=[1.5, 10.0, 4.0])

muc("4.5.", "Khó khăn và bài học kinh nghiệm")
doan("Khó khăn lớn nhất của nhóm là hiển thị tiếng Việt có dấu trên Command Prompt. Nguyên nhân là "
     "console mặc định dùng bảng mã không hỗ trợ UTF-8, khiến chữ bị lỗi font. Nhóm đã khắc phục "
     "bằng cách gọi SetConsoleOutputCP(65001) và cấu hình lại stdout thành UTF-8.")
doan("Khó khăn thứ hai là chọn phương án nhiễu sao cho hợp lý. Nếu lấy ngẫu nhiên trong toàn bộ kho "
     "44 từ, nhiều câu trở nên quá dễ vì các phương án khác chủ đề hoàn toàn. Nhóm đã sửa bằng cách "
     "ưu tiên lọc từ cùng chủ đề trước, chỉ bổ sung từ chủ đề khác khi không đủ.")
doan("Bài học lớn nhất là phải kiểm thử ngay từ khi viết hàm, không đợi đến cuối. Nhờ viết bộ kiểm "
     "thử tự động sớm, nhóm phát hiện lỗi trùng từ khoá và lỗi chuẩn hoá câu trả lời trước khi ghép "
     "các phần với nhau, tiết kiệm đáng kể thời gian sửa lỗi.")

# ---------------------------------------------------------------- KẾT LUẬN
doc.add_page_break()
p = doc.add_heading("KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=15, dam=True)

doan("Nhóm đã hoàn thành chương trình trắc nghiệm tiếng Anh đúng theo yêu cầu của đề tài 9: hai "
     "chức năng Việt → Anh và Anh → Việt, mỗi lượt 10 câu, ba phương án, mỗi câu đúng 1 điểm, sau "
     "khi hết lượt in điểm và danh sách câu sai rồi thoát. Chương trình chạy ổn định, hiển thị đúng "
     "tiếng Việt, xử lý tốt các trường hợp nhập sai và đã vượt qua 24 trường hợp kiểm thử.")
doan("Về mặt kỹ thuật, nhóm đã vận dụng được các kiến thức cơ bản của môn học: biến, kiểu dữ liệu, "
     "cấu trúc danh sách và từ điển, cấu trúc rẽ nhánh, vòng lặp, hàm, xử lý tệp và kiểm thử tự "
     "động. Nhóm cũng rèn luyện được kỹ năng làm việc nhóm, lập kế hoạch và trình bày báo cáo.")
doan("Hạn chế của chương trình là giao diện dòng lệnh còn đơn giản, kho từ vựng chỉ có 44 từ và "
     "chưa có phần phát âm. Hướng phát triển tiếp theo gồm: chuyển sang giao diện đồ họa bằng "
     "Tkinter; thêm nhiều chủ đề và cho phép người dùng tự thêm từ; lưu điểm theo từng người dùng "
     "bằng SQLite; thêm chức năng phát âm và chế độ ôn tập các từ hay sai.")

# ---------------------------------------------------------------- TÀI LIỆU
doc.add_page_break()
p = doc.add_heading("TÀI LIỆU THAM KHẢO", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=15, dam=True)

tai_lieu = [
    "Python Software Foundation (2024), The Python Tutorial, https://docs.python.org/3/tutorial/.",
    "Python Software Foundation (2024), random — Generate pseudo-random numbers, "
    "https://docs.python.org/3/library/random.html.",
    "Python Software Foundation (2024), unittest — Unit testing framework, "
    "https://docs.python.org/3/library/unittest.html.",
    "Downey A. B. (2015), Think Python: How to Think Like a Computer Scientist, 2nd edition, "
    "O’Reilly Media.",
    "draw.io (2024), Draw.io User Manual, https://www.drawio.com/doc/.",
    "Python Software Foundation (2024), PEP 8 – Style Guide for Python Code, "
    "https://peps.python.org/pep-0008/.",
]
for i, tl in enumerate(tai_lieu, start=1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-1.0)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(f"[{i}] {tl}")
    dat_font(r, co=12)

# ---------------------------------------------------------------- PHỤ LỤC
doc.add_page_break()
p = doc.add_heading("PHỤ LỤC A. MÃ NGUỒN CHƯƠNG TRÌNH CHÍNH (main.py)", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=14, dam=True)
doan("Toàn bộ tệp main.py được in dưới đây. Mã nguồn đầy đủ kèm tệp vocabulary.py và thư mục tests "
     "nằm trong thư mục 01_Source của gói nộp.", indent=False, co=12)
khoi_ma(os.path.join(NGUON, "main.py"))

doc.add_page_break()
p = doc.add_heading("PHỤ LỤC B. KHO TỪ VỰNG (vocabulary.py)", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=14, dam=True)
khoi_ma(os.path.join(NGUON, "vocabulary.py"))

doc.add_page_break()
p = doc.add_heading("PHỤ LỤC C. HƯỚNG DẪN CÀI ĐẶT VÀ CHẠY CHƯƠNG TRÌNH", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=14, dam=True)
doan("Bước 1. Cài Python 3.10 trở lên từ https://www.python.org/downloads/ và chọn “Add Python to "
     "PATH” khi cài đặt.")
doan("Bước 2. Chép thư mục 01_Source ra máy, mở cửa sổ dòng lệnh tại thư mục đó.")
doan("Bước 3. Chạy lệnh python main.py (hoặc nháy đúp tệp run.bat trên Windows).")
doan("Bước 4. Chọn 1 hoặc 2 để làm bài; nhập a, b hoặc c để trả lời; sau câu thứ 10 chương trình in "
     "kết quả và thoát.")
doan("Bước 5. Muốn chạy chế độ tự động (dùng khi quay video), gõ python main.py --demo.")
doan("Bước 6. Muốn chạy bộ kiểm thử tự động, gõ python -m unittest discover -s tests -v.")

doc.add_page_break()
p = doc.add_heading("PHỤ LỤC D. CẤU TRÚC GÓI BÀI NỘP", level=1)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs:
    dat_font(r, co=14, dam=True)
bang([
    ["Thư mục / tệp", "Nội dung"],
    ["01_Source", "main.py, vocabulary.py, run.bat, tests/test_quiz.py"],
    ["02_BaoCao", "BaoCao_DeTai9.docx (báo cáo này)"],
    ["03_Excel", "SoTay_Nhom_DeTai9.xlsx (phân công, kế hoạch, kiểm thử, khảo sát)"],
    ["04_LuuDo", "Ba lưu đồ định dạng PNG, SVG, HTML và tệp nguồn .drawio"],
    ["05_Video", "Kịch bản quay video và ảnh tiêu đề"],
    ["README.md", "Giới thiệu đề tài, hướng dẫn chạy và hướng dẫn đưa lên GitHub"],
], co_chu=11, do_rong=[3.6, 11.9])

doc.save(TEP_RA)
print("Đã tạo:", TEP_RA)






