# Đề tài 9 — Chương trình trả lời câu hỏi trắc nghiệm tiếng Anh

Bài tập nhóm môn **Nhập môn lập trình**. Chương trình giúp người dùng học từ vựng tiếng Anh qua hai
chức năng trắc nghiệm: **Việt → Anh** và **Anh → Việt**. Mỗi lượt đúng 10 câu, mỗi câu 3 phương án,
trả lời đúng được 1 điểm; hết lượt chương trình in điểm, liệt kê các câu trả lời sai rồi thoát.

- Ngôn ngữ: **Python 3** (chỉ dùng thư viện chuẩn)
- Kho dữ liệu: **44 từ vựng**, 6 chủ đề
- Kiểm thử: **24 test case tự động** (unittest) + bảng kiểm thử thủ công

---

## 1. Chạy nhanh

```bash
cd 01_Source
python main.py            # chơi bình thường
python main.py --demo     # chạy tự động (dùng khi quay video)
python -m unittest discover -s tests -v   # chạy 24 kiểm thử
```

Trên Windows: nháy đúp `01_Source\run.bat`.

---

## 2. Cấu trúc gói bài nộp

| Thư mục / tệp | Nội dung |
|---|---|
| `01_Source/` | `main.py`, `vocabulary.py`, `run.bat`, `run_demo.bat`, `tests/test_quiz.py` |
| `02_BaoCao/BaoCao_DeTai9.docx` | Báo cáo Word 37 trang: bìa, mục lục, 4 chương, kết luận, tài liệu tham khảo, phụ lục mã nguồn |
| `03_Excel/SoTay_Nhom_DeTai9.xlsx` | Phân công, kế hoạch + biểu đồ Gantt, nhật ký tiến độ, bảng kiểm thử 24 TC, phiếu khảo sát (để trống) |
| `04_LuuDo/` | 3 lưu đồ: `luudo_tongquat`, `luudo_mot_luot`, `luudo_sinh_cau_hoi` (PNG 2200px, SVG, HTML, `.drawio`) |
| `05_Video/` | `KichBan_Video.md` (kịch bản 8 cảnh, lời thoại), `title_card.png` (ảnh tiêu đề 1920×1080) |
| `README.md` | Tệp này |

> Video `.mp4` chưa có trong gói vì cần giọng thuyết minh của nhóm. Quay theo `05_Video/KichBan_Video.md`
> (khoảng 3–4 phút, xuất ≤ 50 MB), sau đó đặt vào thư mục `05_Video/`.

---

## 3. Đối chiếu với tiêu chí chấm điểm

| Mã | Tiêu chí | Sản phẩm tương ứng |
|---|---|---|
| CK1 | Lựa chọn giải pháp phù hợp, có lý do thuyết phục | Mục 1.5 (so sánh C/Python, list/dict, thuật toán, công cụ) |
| CK2 | Cài đặt dữ liệu và thuật toán, chương trình chạy đúng | `01_Source`, mục 2.2–2.4, 3.2 |
| CK3 | Liệt kê và áp dụng các trường hợp kiểm thử (chuẩn + ngoại lệ) | Bảng 3.3 (24 TC), `tests/test_quiz.py`, sheet `4.KiemThu` |
| CK4 | Dùng công cụ mô hình hoá (draw.io) để biểu diễn thuật toán | `04_LuuDo` (3 lưu đồ + tệp `.drawio`), mục 2.5 |
| CK5 | Lập kế hoạch, phân công, theo dõi tiến độ | Chương 4, sheet `1.PhanCong`, `2.KeHoach`, `3.TienDo`, biểu đồ Gantt + biểu đồ tròn |
| CK6 | Báo cáo logic, đúng chính tả, đủ tệp theo yêu cầu | `BaoCao_DeTai9.docx`, checklist ở sheet `0.ThongTin` |
| CLO3 | Lưu trữ và trao đổi dữ liệu trên GitHub | `PUSH_GITHUB.md`, `.github/workflows/tests.yml`, repo git cục bộ đã commit sẵn |

---

## 4. Những chỗ cần bạn tự điền

Các chỗ đánh dấu `[...]` là chỗ cần điền thông tin thật (nhóm chưa cung cấp):

- `[Tên trường]`, `[Tên khoa]`, `[Họ tên giảng viên]`, `[Mã lớp]`, `[Số nhóm]`, `[Địa điểm]`
- `[Họ tên 1]`, `[Họ tên 2]`, `[Họ tên 3]`, `[MSSV]`

Xuất hiện trong: báo cáo Word (bìa, chương 4), Excel (sheet `0.ThongTin`, `1.PhanCong`, `3.TienDo`),
`05_Video/KichBan_Video.md`, `make_title_card.py`.

**Mục lục Word:** mở bằng Microsoft Word, bấm `Ctrl+A` rồi `F9` (chọn Update entire table) để mục lục
hiện số trang.

**Khảo sát:** đang để trống theo yêu cầu — sheet `5.KhaoSat` trong Excel và Bảng 4.4 trong báo cáo.

---

## 5. Công cụ đã dùng

Python 3.12 · Visual Studio Code · draw.io (app.diagrams.net) · Git/GitHub · python-docx/openpyxl (sinh
báo cáo) · Pillow (vẽ lưu đồ và ảnh minh hoạ).
