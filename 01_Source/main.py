# -*- coding: utf-8 -*-
"""
=====================================================================
 ĐỀ TÀI 9: CHƯƠNG TRÌNH TRẢ LỜI CÂU HỎI TRẮC NGHIỆM TIẾNG ANH
 Môn học : Nhập môn lập trình
 Nhóm    : [Tên nhóm]
 Thành viên: [Họ tên - MSSV] (xem file Excel phân công)
---------------------------------------------------------------------
 CHỨC NĂNG
   1. Trắc nghiệm Việt -> Anh : hiện nghĩa tiếng Việt, chọn từ tiếng Anh
   2. Trắc nghiệm Anh -> Việt : hiện từ tiếng Anh, chọn nghĩa tiếng Việt
   Mỗi lượt gồm 10 câu, mỗi câu đúng được 1 điểm. Sau khi trả lời đủ
   10 câu, chương trình in điểm và danh sách các câu trả lời sai rồi thoát.
---------------------------------------------------------------------
 CÁCH CHẠY
   python main.py            -> chế độ bình thường
   python main.py --demo     -> chế độ tự động (dùng để quay video demo)
=====================================================================
"""

import os
import sys
import time
import random
import datetime

from vocabulary import TU_VUNG

# ------------------------- HẰNG SỐ CẤU HÌNH -------------------------
SO_CAU_MOI_LUOT = 10          # số câu hỏi của mỗi lượt chơi
SO_PHUONG_AN = 3              # mỗi câu có 3 phương án: a, b, c
TEP_LICH_SU = "lich_su_ket_qua.txt"
THU_MUC_CHUONG_TRINH = os.path.dirname(os.path.abspath(__file__))
DO_RONG = 64                  # độ rộng khung chữ trên màn hình

# ------------------------- MÀU SẮC CHO CONSOLE -------------------------
MAU = {
    "bat": False,
    "xanh": "\033[92m",
    "do": "\033[91m",
    "vang": "\033[93m",
    "xanh_lo": "\033[96m",
    "dam": "\033[1m",
    "het": "\033[0m",
}


# =====================================================================
#  PHẦN 1. CÁC HÀM TIỆN ÍCH GIAO DIỆN
# =====================================================================
def cau_hinh_console():
    """Bật chế độ màu ANSI và bảng mã UTF-8 trên Windows để hiển thị tiếng Việt."""
    la_windows = os.name == "nt"
    # Cho phép in tiếng Việt ra màn hình console
    for dong in (sys.stdout, sys.stderr):
        try:
            dong.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    if not la_windows:
        MAU["bat"] = sys.stdout.isatty()
        return
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        kernel32.SetConsoleOutputCP(65001)          # mã hóa UTF-8
        kernel32.SetConsoleCP(65001)
        the_man_hinh = kernel32.GetStdHandle(-11)
        che_do = ctypes.c_uint32()
        if kernel32.GetConsoleMode(the_man_hinh, ctypes.byref(che_do)):
            # 0x0004 = ENABLE_VIRTUAL_TERMINAL_PROCESSING
            kernel32.SetConsoleMode(the_man_hinh, che_do.value | 0x0004)
        MAU["bat"] = True
    except Exception:
        MAU["bat"] = False


def in_mau(noi_dung="", mau=None):
    """In một dòng chữ ra màn hình, có thể kèm màu."""
    if mau and MAU["bat"]:
        print(MAU[mau] + str(noi_dung) + MAU["het"])
    else:
        print(noi_dung)


def in_duong_ke(ky_tu="="):
    print(ky_tu * DO_RONG)


def in_tieu_de(noi_dung):
    """In tiêu đề được canh giữa giữa hai đường kẻ."""
    in_duong_ke()
    print(noi_dung.center(DO_RONG))
    in_duong_ke()


def in_banner():
    """In phần giới thiệu chương trình khi mới khởi động."""
    print()
    in_duong_ke()
    print("CHƯƠNG TRÌNH TRẮC NGHIỆM TỪ VỰNG TIẾNG ANH".center(DO_RONG))
    print("Nhập môn lập trình - Đề tài 9".center(DO_RONG))
    in_duong_ke()
    print(f"  Kho từ vựng : {len(TU_VUNG)} từ, 6 chủ đề")
    print(f"  Mỗi lượt    : {SO_CAU_MOI_LUOT} câu hỏi")
    print(f"  Cách tính   : mỗi câu đúng được 1 điểm")
    print()


def hien_thi_menu():
    """Hiển thị menu chính của chương trình."""
    in_tieu_de("MENU CHÍNH")
    print("  1. Trắc nghiệm Việt -> Anh  (hiện tiếng Việt, chọn tiếng Anh)")
    print("  2. Trắc nghiệm Anh -> Việt  (hiện tiếng Anh, chọn tiếng Việt)")
    print("  0. Thoát chương trình")
    in_duong_ke("-")


def doc_lua_chon_menu():
    """Đọc và kiểm tra lựa chọn menu. Chỉ chấp nhận 0, 1 hoặc 2."""
    while True:
        lua_chon = input("  Nhập lựa chọn của bạn (0-2): ").strip()
        if lua_chon in ("0", "1", "2"):
            return lua_chon
        in_mau("  [!] Lựa chọn không hợp lệ. Vui lòng nhập 0, 1 hoặc 2.", "vang")


# =====================================================================
#  PHẦN 2. SINH CÂU HỎI
# =====================================================================
def lay_danh_sach_tu(cau_hoi):
    """Lấy danh sách phương án đã trộn của một câu hỏi."""
    return cau_hoi["phuong_an"]


def tao_cau_hoi(so_thu_tu, tu, huong, kho_tu=None):
    """
    Tạo một câu hỏi trắc nghiệm từ một từ vựng.

    Tham số:
        so_thu_tu : số thứ tự của câu (1, 2, 3, ...)
        tu        : từ vựng gốc (dict có khóa en / vi / chu_de)
        huong     : "vi_en" (hỏi tiếng Việt, đáp án tiếng Anh)
                    hoặc "en_vi" (hỏi tiếng Anh, đáp án tiếng Việt)
    Trả về: một dict mô tả câu hỏi.
    """
    if kho_tu is None:
        kho_tu = TU_VUNG

    if huong == "vi_en":
        tu_khoa = tu["vi"]          # từ được hỏi: tiếng Việt
        dap_an = tu["en"]           # đáp án đúng: tiếng Anh
        khoa_dap_an = "en"
        nhan = "tiếng Anh"
    else:
        tu_khoa = tu["en"]          # từ được hỏi: tiếng Anh
        dap_an = tu["vi"]           # đáp án đúng: tiếng Việt
        khoa_dap_an = "vi"
        nhan = "tiếng Việt"

    # Ưu tiên chọn phương án nhiễu cùng chủ đề để câu hỏi không bị "dễ quá"
    cung_chu_de = []
    khac_chu_de = []
    for t in kho_tu:
        gia_tri = t[khoa_dap_an]
        if gia_tri == dap_an:
            continue
        if t["chu_de"] == tu["chu_de"]:
            cung_chu_de.append(gia_tri)
        else:
            khac_chu_de.append(gia_tri)

    can_lay = SO_PHUONG_AN - 1
    nhieu = random.sample(cung_chu_de, min(can_lay, len(cung_chu_de)))
    if len(nhieu) < can_lay:
        con_thieu = can_lay - len(nhieu)
        nhieu += random.sample(khac_chu_de, con_thieu)

    phuong_an = [dap_an] + nhieu
    random.shuffle(phuong_an)

    return {
        "so_thu_tu": so_thu_tu,
        "tu_khoa": tu_khoa,
        "nhan": nhan,
        "dap_an_dung": dap_an,
        "phuong_an": phuong_an,
        "tra_loi": None,
        "dung": False,
    }


def tao_danh_sach_cau_hoi(huong, so_cau=SO_CAU_MOI_LUOT, kho_tu=None):
    """
    Tạo danh sách câu hỏi cho một lượt chơi.
    Các từ được chọn ngẫu nhiên, không trùng nhau.
    """
    if kho_tu is None:
        kho_tu = TU_VUNG
    if huong not in ("vi_en", "en_vi"):
        raise ValueError("Hướng câu hỏi chỉ có thể là 'vi_en' hoặc 'en_vi'.")
    if so_cau > len(kho_tu):
        raise ValueError("Kho từ vựng không đủ số câu yêu cầu.")

    cac_tu = random.sample(kho_tu, so_cau)
    danh_sach = []
    for chi_so, tu in enumerate(cac_tu, start=1):
        danh_sach.append(tao_cau_hoi(chi_so, tu, huong, kho_tu))
    return danh_sach


def tao_noi_dung_cau_hoi(cau_hoi, so_thu_tu, tong_so_cau):
    """Ghép nội dung hiển thị của một câu hỏi (dạng chuỗi nhiều dòng)."""
    dong = [f'Câu {so_thu_tu}/{tong_so_cau}: "{cau_hoi["tu_khoa"]}" '
            f'có {cau_hoi["nhan"]} là gì?']
    for chi_so, phuong_an in enumerate(cau_hoi["phuong_an"]):
        dong.append(f'   {"abc"[chi_so]}) {phuong_an}')
    return "\n".join(dong)


def chuan_hoa_tra_loi(chuoi):
    """
    Chuẩn hóa câu trả lời của người dùng.
    Chấp nhận: 'a', 'A', ' a ', 'a.', 'b)' ... Trả về 'a'/'b'/'c' hoặc None.
    """
    if chuoi is None:
        return None
    chuoi = str(chuoi).strip().lower()
    chuoi = chuoi.replace(".", "").replace(")", "").replace(" ", "")
    if chuoi in ("a", "b", "c"):
        return chuoi
    return None


def chu_cai_cua(cau_hoi, noi_dung):
    """Trả về chữ cái (a/b/c) tương ứng với một phương án của câu hỏi."""
    for chi_so, phuong_an in enumerate(cau_hoi["phuong_an"]):
        if phuong_an == noi_dung:
            return "abc"[chi_so]
    return "?"


# =====================================================================
#  PHẦN 3. CHẠY MỘT LƯỢT TRẮC NGHIỆM
# =====================================================================
def chay_luot(huong, ham_nhap=None, ham_in=in_mau, tre_giay=0.0):
    """
    Chạy một lượt gồm SO_CAU_MOI_LUOT câu hỏi.

    Tham số:
        huong    : "vi_en" hoặc "en_vi"
        ham_nhap : hàm dùng để lấy câu trả lời (mặc định là input()).
                   Chương trình tự động (chế độ --demo) hoặc bài kiểm thử
                   có thể truyền vào một hàm khác.
        ham_in   : hàm dùng để in (mặc định in_mau)
        tre_giay : thời gian chờ trước mỗi câu (dùng cho video demo)
    Trả về: danh sách câu hỏi kèm câu trả lời của người dùng.
    """
    if ham_nhap is None:
        def ham_nhap(cau_hoi):
            return input("  Đáp án của bạn: ")

    ten_chuc_nang = ("Trắc nghiệm Việt -> Anh" if huong == "vi_en"
                     else "Trắc nghiệm Anh -> Việt")
    ham_in("=" * DO_RONG)
    ham_in(ten_chuc_nang.center(DO_RONG))
    ham_in("=" * DO_RONG)
    danh_sach = tao_danh_sach_cau_hoi(huong, SO_CAU_MOI_LUOT)

    for so_thu_tu, cau_hoi in enumerate(danh_sach, start=1):
        if tre_giay > 0:
            time.sleep(tre_giay)
        ham_in("")
        ham_in(tao_noi_dung_cau_hoi(cau_hoi, so_thu_tu, len(danh_sach)))

        while True:                                  # nhập đến khi hợp lệ
            tra_loi = chuan_hoa_tra_loi(ham_nhap(cau_hoi))
            if tra_loi is not None:
                break
            ham_in("  [!] Chỉ được nhập a, b hoặc c.", "vang")

        cau_hoi["tra_loi"] = tra_loi
        chi_so = "abc".index(tra_loi)
        cau_hoi["tra_loi_noi_dung"] = cau_hoi["phuong_an"][chi_so]
        cau_hoi["dung"] = (cau_hoi["tra_loi_noi_dung"] == cau_hoi["dap_an_dung"])

        if cau_hoi["dung"]:
            ham_in("  -> Chính xác! (+1 điểm)", "xanh")
        else:
            ham_in(f'  -> Sai. Đáp án đúng là '
                   f'{chu_cai_cua(cau_hoi, cau_hoi["dap_an_dung"])}) '
                   f'{cau_hoi["dap_an_dung"]}', "do")

    return danh_sach


def dem_cau_dung(danh_sach):
    """Đếm số câu trả lời đúng trong một lượt."""
    so_dung = 0
    for cau_hoi in danh_sach:
        if cau_hoi["dung"]:
            so_dung += 1
    return so_dung


def xep_loai(diem):
    """Xếp loại học lực theo điểm (thang 10)."""
    if diem >= 9.5:
        return "Xuất sắc"
    if diem >= 8.0:
        return "Giỏi"
    if diem >= 6.5:
        return "Khá"
    if diem >= 5.0:
        return "Trung bình"
    return "Yếu"


def in_ket_qua(danh_sach, huong):
    """In điểm số và danh sách các câu trả lời sai, sau đó trả về điểm."""
    tong_so_cau = len(danh_sach)
    so_dung = dem_cau_dung(danh_sach)
    diem = so_dung                  # 1 câu đúng = 1 điểm, thang 10
    ten_chuc_nang = ("Trắc nghiệm Việt -> Anh" if huong == "vi_en"
                     else "Trắc nghiệm Anh -> Việt")

    print()
    in_tieu_de("KẾT QUẢ")
    print(f"  Chức năng   : {ten_chuc_nang}")
    print(f"  Số câu đúng : {so_dung}/{tong_so_cau}")
    print(f"  Điểm        : {diem}/{tong_so_cau} điểm")
    print(f"  Xếp loại    : {xep_loai(diem * 10.0 / tong_so_cau)}")

    cau_sai = [c for c in danh_sach if not c["dung"]]
    in_duong_ke("-")
    if cau_sai:
        print(f"  CÁC CÂU TRẢ LỜI SAI ({len(cau_sai)} câu):")
        for cau_hoi in cau_sai:
            print(f'   Câu {cau_hoi["so_thu_tu"]}: "{cau_hoi["tu_khoa"]}" '
                  f'-> {cau_hoi["nhan"]} là gì?')
            print(f'      Bạn chọn  : {cau_hoi["tra_loi"]}) '
                  f'{cau_hoi["tra_loi_noi_dung"]}')
            print(f'      Đáp án đúng: {chu_cai_cua(cau_hoi, cau_hoi["dap_an_dung"])}) '
                  f'{cau_hoi["dap_an_dung"]}')
    else:
        print("  Tuyệt vời! Bạn đã trả lời đúng tất cả các câu hỏi.")
    in_duong_ke()
    return diem


def luu_lich_su(huong, so_dung, tong_so_cau):
    """Ghi kết quả của lượt chơi vào tệp lich_su_ket_qua.txt (nếu ghi được)."""
    duong_dan = os.path.join(THU_MUC_CHUONG_TRINH, TEP_LICH_SU)
    thoi_diem = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    ten_chuc_nang = "Việt->Anh" if huong == "vi_en" else "Anh->Việt"
    dong = f"{thoi_diem} | {ten_chuc_nang} | {so_dung}/{tong_so_cau}\n"
    try:
        with open(duong_dan, "a", encoding="utf-8") as tep:
            tep.write(dong)
        print(f"  (Đã lưu kết quả vào tệp {TEP_LICH_SU})")
    except OSError:
        print("  (Không ghi được tệp lịch sử, bỏ qua bước này)")


# =====================================================================
#  PHẦN 4. CHƯƠNG TRÌNH CHÍNH
# =====================================================================
def tao_ham_nhap_tu_dong(ti_le_dung=0.7, tre_giay=0.8):
    """
    Tạo hàm nhập tự động cho chế độ --demo (dùng khi quay video).
    Hàm này tự chọn đáp án: khoảng ti_le_dung số câu chọn đúng.
    """
    def nhap_tu_dong(cau_hoi):
        time.sleep(tre_giay)
        so_dung = random.random() < ti_le_dung
        if so_dung:
            chu_cai = chu_cai_cua(cau_hoi, cau_hoi["dap_an_dung"])
        else:
            cac_chu_cai = ["a", "b", "c"]
            cac_chu_cai.remove(chu_cai_cua(cau_hoi, cau_hoi["dap_an_dung"]))
            chu_cai = random.choice(cac_chu_cai)
        print(f"  Đáp án của bạn: {chu_cai}".rjust(0))
        return chu_cai
    return nhap_tu_dong


def chay_che_do_demo():
    """Chạy tự động cả 2 chức năng (không cần nhập tay) để quay video demo."""
    cau_hinh_console()
    in_banner()
    for huong in ("vi_en", "en_vi"):
        danh_sach = chay_luot(huong, ham_nhap=tao_ham_nhap_tu_dong(), tre_giay=0.5)
        so_dung = in_ket_qua(danh_sach, huong)
        luu_lich_su(huong, so_dung, len(danh_sach))
        time.sleep(2.0)


def main():
    """Điểm bắt đầu của chương trình."""
    cau_hinh_console()
    in_banner()

    while True:
        hien_thi_menu()
        lua_chon = doc_lua_chon_menu()

        if lua_chon == "0":
            print()
            in_mau("  Tạm biệt và hẹn gặp lại!", "xanh_lo")
            return

        huong = "vi_en" if lua_chon == "1" else "en_vi"
        danh_sach = chay_luot(huong)
        so_dung = in_ket_qua(danh_sach, huong)
        luu_lich_su(huong, so_dung, len(danh_sach))

        # Theo yêu cầu: sau 10 câu thì in kết quả và thoát chương trình
        input("\n  Nhấn Enter để thoát chương trình...")
        return


if __name__ == "__main__":
    if "--demo" in sys.argv:
        chay_che_do_demo()
    else:
        main()
