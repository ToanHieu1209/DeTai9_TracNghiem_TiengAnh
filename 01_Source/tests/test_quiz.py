# -*- coding: utf-8 -*-
"""
test_quiz.py - Bộ kiểm thử tự động cho chương trình trắc nghiệm tiếng Anh.

Cách chạy (từ thư mục 01_Source):
    python -m unittest discover -s tests -v

Mỗi hàm test_... là một trường hợp kiểm thử, tương ứng với các dòng
trong bảng kiểm thử (file Excel, sheet "KiemThu").
"""

import os
import sys
import unittest

# Cho phép import main.py và vocabulary.py ở thư mục cha
THU_MUC_GOC = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if THU_MUC_GOC not in sys.path:
    sys.path.insert(0, THU_MUC_GOC)

import main
from vocabulary import TU_VUNG


def bo_qua_in(noi_dung, mau=None):
    """Hàm in rỗng: dùng để bỏ qua phần hiển thị khi kiểm thử."""
    return None


def tra_loi_dung(cau_hoi):
    """Luôn chọn đúng đáp án của câu hỏi."""
    chi_so = cau_hoi["phuong_an"].index(cau_hoi["dap_an_dung"])
    return "abc"[chi_so]


def tra_loi_sai(cau_hoi):
    """Luôn chọn một đáp án sai."""
    chi_so_dung = cau_hoi["phuong_an"].index(cau_hoi["dap_an_dung"])
    chi_so_sai = (chi_so_dung + 1) % 3
    return "abc"[chi_so_sai]


class TestKhoTuVung(unittest.TestCase):
    """Kiểm tra dữ liệu từ vựng."""

    def test_so_luong_tu(self):
        self.assertEqual(len(TU_VUNG), 44)

    def test_moi_tu_co_du_khoa(self):
        for tu in TU_VUNG:
            self.assertIn("en", tu)
            self.assertIn("vi", tu)
            self.assertIn("chu_de", tu)

    def test_khong_trung_tu_tieng_anh(self):
        ds = [tu["en"] for tu in TU_VUNG]
        self.assertEqual(len(ds), len(set(ds)))

    def test_khong_trung_nghia_tieng_viet(self):
        ds = [tu["vi"] for tu in TU_VUNG]
        self.assertEqual(len(ds), len(set(ds)))

    def test_moi_chu_de_co_it_nhat_3_tu(self):
        dem = {}
        for tu in TU_VUNG:
            dem[tu["chu_de"]] = dem.get(tu["chu_de"], 0) + 1
        for chu_de, so_luong in dem.items():
            self.assertGreaterEqual(so_luong, 3, f"Chủ đề {chu_de} quá ít từ")


class TestSinhCauHoi(unittest.TestCase):
    """Kiểm tra việc sinh câu hỏi."""

    def test_du_so_cau(self):
        ds = main.tao_danh_sach_cau_hoi("vi_en", 10)
        self.assertEqual(len(ds), 10)

    def test_khong_lap_tu_khoa(self):
        ds = main.tao_danh_sach_cau_hoi("vi_en", 10)
        ds_tu_khoa = [c["tu_khoa"] for c in ds]
        self.assertEqual(len(ds_tu_khoa), len(set(ds_tu_khoa)))

    def test_moi_cau_co_3_phuong_an_khac_nhau(self):
        ds = main.tao_danh_sach_cau_hoi("vi_en", 10)
        for cau in ds:
            self.assertEqual(len(cau["phuong_an"]), 3)
            self.assertEqual(len(set(cau["phuong_an"])), 3)

    def test_dap_an_dung_nam_trong_phuong_an(self):
        for huong in ("vi_en", "en_vi"):
            ds = main.tao_danh_sach_cau_hoi(huong, 10)
            for cau in ds:
                self.assertIn(cau["dap_an_dung"], cau["phuong_an"])

    def test_huong_viet_anh(self):
        ds = main.tao_danh_sach_cau_hoi("vi_en", 10)
        tap_tieng_anh = {tu["en"] for tu in TU_VUNG}
        tap_tieng_viet = {tu["vi"] for tu in TU_VUNG}
        for cau in ds:
            self.assertIn(cau["tu_khoa"], tap_tieng_viet)
            self.assertIn(cau["dap_an_dung"], tap_tieng_anh)

    def test_huong_anh_viet(self):
        ds = main.tao_danh_sach_cau_hoi("en_vi", 10)
        tap_tieng_anh = {tu["en"] for tu in TU_VUNG}
        tap_tieng_viet = {tu["vi"] for tu in TU_VUNG}
        for cau in ds:
            self.assertIn(cau["tu_khoa"], tap_tieng_anh)
            self.assertIn(cau["dap_an_dung"], tap_tieng_viet)

    def test_phuong_an_nhieu_cung_chu_de(self):
        # Chỉ kiểm tra với các chủ đề có từ 3 từ trở lên
        tu = TU_VUNG[0]
        self.assertEqual(tu["chu_de"], "Do vat hoc tap")
        cau = main.tao_cau_hoi(1, tu, "vi_en")
        cung_chu_de = {t["en"] for t in TU_VUNG if t["chu_de"] == tu["chu_de"]}
        for phuong_an in cau["phuong_an"]:
            self.assertIn(phuong_an, cung_chu_de)

    def test_huong_khong_hop_le(self):
        with self.assertRaises(ValueError):
            main.tao_danh_sach_cau_hoi("abc", 10)

    def test_so_cau_vuot_qua_kho_tu(self):
        with self.assertRaises(ValueError):
            main.tao_danh_sach_cau_hoi("vi_en", 100)


class TestChuanHoaTraLoi(unittest.TestCase):
    """Kiểm tra việc chuẩn hóa câu trả lời người dùng."""

    def test_cac_bien_the_hop_le(self):
        for chuoi in ("a", "A", " a ", "a.", "b)", "B", " c. "):
            self.assertIn(main.chuan_hoa_tra_loi(chuoi), ("a", "b", "c"))

    def test_gia_tri_khong_hop_le(self):
        for chuoi in ("d", "1", "", "   ", "ab", None, "chọn a"):
            self.assertIsNone(main.chuan_hoa_tra_loi(chuoi))

    def test_chu_cai_cua_dap_an(self):
        cau = {"phuong_an": ["x", "y", "z"], "dap_an_dung": "y"}
        self.assertEqual(main.chu_cai_cua(cau, "y"), "b")


class TestChayLuot(unittest.TestCase):
    """Kiểm tra một lượt 10 câu hỏi."""

    def test_tra_loi_dung_het(self):
        ds = main.chay_luot("vi_en", ham_nhap=tra_loi_dung, ham_in=bo_qua_in)
        self.assertEqual(main.dem_cau_dung(ds), 10)

    def test_tra_loi_sai_het(self):
        ds = main.chay_luot("en_vi", ham_nhap=tra_loi_sai, ham_in=bo_qua_in)
        self.assertEqual(main.dem_cau_dung(ds), 0)

    def test_nhap_sai_duoc_nhac_lai(self):
        so_lan_goi = {"dem": 0}

        def nhap(cau_hoi):
            so_lan_goi["dem"] += 1
            if so_lan_goi["dem"] % 2 == 1:
                return "z"          # lần đầu nhập sai
            return tra_loi_dung(cau_hoi)   # sau đó nhập đúng

        ds = main.chay_luot("vi_en", ham_nhap=nhap, ham_in=bo_qua_in)
        self.assertEqual(main.dem_cau_dung(ds), 10)
        self.assertEqual(so_lan_goi["dem"], 20)

    def test_luu_lai_cau_tra_loi(self):
        ds = main.chay_luot("vi_en", ham_nhap=tra_loi_sai, ham_in=bo_qua_in)
        for cau in ds:
            self.assertIsNotNone(cau["tra_loi"])
            self.assertIn(cau["tra_loi"], ("a", "b", "c"))
            self.assertFalse(cau["dung"])


class TestTinhDiem(unittest.TestCase):
    """Kiểm tra cách tính điểm và xếp loại."""

    def test_diem_10(self):
        cau = {"dung": True}
        ds = [dict(cau) for _ in range(10)]
        self.assertEqual(main.dem_cau_dung(ds), 10)

    def test_diem_0(self):
        ds = [{"dung": False} for _ in range(10)]
        self.assertEqual(main.dem_cau_dung(ds), 0)

    def test_xep_loai(self):
        self.assertEqual(main.xep_loai(10), "Xuất sắc")
        self.assertEqual(main.xep_loai(9), "Giỏi")
        self.assertEqual(main.xep_loai(7), "Khá")
        self.assertEqual(main.xep_loai(5), "Trung bình")
        self.assertEqual(main.xep_loai(4), "Yếu")


if __name__ == "__main__":
    unittest.main(verbosity=2)
