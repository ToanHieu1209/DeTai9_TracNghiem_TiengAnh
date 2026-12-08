# KỊCH BẢN QUAY VIDEO DEMO

**Đề tài 9 – Chương trình trả lời câu hỏi trắc nghiệm tiếng Anh**
Môn: Nhập môn lập trình · Nhóm: [Số nhóm] · Lớp: [Mã lớp]

> Video cần có 3 nội dung bắt buộc theo yêu cầu: **tên đề tài**, **thành viên nhóm**,
> **từng tính năng đã xây dựng**. Kịch bản dưới đây đã bao gồm cả ba phần.
> Thời lượng dự kiến: **3 phút 30 giây**. Dung lượng sau khi xuất: khoảng **25–40 MB** (đạt mức ≤ 50 MB).

---

## 0. Chuẩn bị trước khi quay (5 phút)

| Việc cần làm | Cách làm |
|---|---|
| Mở sẵn 2 cửa sổ | Cửa sổ 1: Command Prompt tại `01_Source`. Cửa sổ 2: thư mục gói bài nộp (để giới thiệu cấu trúc) |
| Phóng to chữ terminal | Chuột phải thanh tiêu đề Command Prompt → Properties → Font: **Consolas, cỡ 20**; Layout: 120 x 40 |
| Tắt thông báo | Bật chế độ Focus Assist (Windows) để không hiện thông báo khi quay |
| Kiểm tra âm thanh | Nói thử 5 giây, nghe lại; nếu tiếng nhỏ thì dùng tai nghe có micro |
| Quay màn hình | Nhấn **Win + G** → chọn Capture → Start recording (hoặc dùng OBS Studio) |
| Ảnh tiêu đề | Mở `05_Video/title_card.png` bằng Photos, để chế độ toàn màn hình |

---

## 1. Bảng phân cảnh chi tiết

### Cảnh 1 — Tiêu đề (0:00 – 0:20)

**Hình ảnh:** Ảnh `title_card.png` toàn màn hình.

**Lời thoại:**
> "Xin chào thầy cô và các bạn. Nhóm em thực hiện đề tài số 9: Chương trình trả lời câu hỏi trắc
> nghiệm tiếng Anh, thuộc môn Nhập môn lập trình. Nhóm em gồm ba thành viên: bạn [Họ tên 1] là
> nhóm trưởng, bạn [Họ tên 2] phụ trách lập trình chính, và bạn [Họ tên 3] phụ trách thiết kế và
> kiểm thử."

**Thao tác:** Không thao tác, giữ ảnh tĩnh.

---

### Cảnh 2 — Giới thiệu mục tiêu và cấu trúc chương trình (0:20 – 0:50)

**Hình ảnh:** Cửa sổ File Explorer mở thư mục `01_Source` (thấy `main.py`, `vocabulary.py`, `run.bat`, thư mục `tests`).

**Lời thoại:**
> "Chương trình giúp người dùng học từ vựng tiếng Anh qua hai chức năng. Chức năng một hiển thị
> từ tiếng Việt và người dùng chọn đáp án tiếng Anh. Chức năng hai làm ngược lại: hiển thị từ
> tiếng Anh và người dùng chọn nghĩa tiếng Việt. Mỗi lượt có đúng 10 câu, mỗi câu có ba phương án
> a, b, c, trả lời đúng được một điểm. Hết 10 câu, chương trình in điểm và danh sách các câu trả
> lời sai rồi tự thoát, đúng như yêu cầu của đề bài. Chương trình viết bằng Python, chỉ dùng thư
> viện chuẩn, gồm hai tệp chính là main.py và vocabulary.py, kèm bộ kiểm thử tự động trong thư mục tests."

**Thao tác:** Rê chuột lần lượt qua từng tệp, mở nhanh `vocabulary.py` để thấy danh sách 44 từ.

---

### Cảnh 3 — Demo chức năng 1: Trắc nghiệm Việt → Anh (0:50 – 2:00)

**Hình ảnh:** Cửa sổ Command Prompt.

**Thao tác:**
1. Gõ `python main.py` → Enter.
2. Chờ menu hiện ra (2 giây).
3. Nhập `1` → Enter.
4. Trả lời 10 câu: cố ý trả lời **sai 2–3 câu** (ví dụ câu 2, câu 5 nhập một đáp án sai) để phần kết quả có nội dung.
5. Dừng lại đọc bảng kết quả.

**Lời thoại (nói trong lúc thao tác):**
> "Đây là màn hình chính của chương trình. Menu có ba lựa chọn: một là trắc nghiệm Việt sang Anh,
> hai là trắc nghiệm Anh sang Việt, không là thoát. Em chọn một. Chương trình hiển thị câu hỏi
> tiếng Việt kèm ba đáp án tiếng Anh được trộn ngẫu nhiên. Em trả lời bằng cách nhập a, b hoặc c.
> Khi trả lời đúng, chương trình báo Chính xác và cộng một điểm. Khi trả lời sai, chương trình
> báo Sai và cho biết đáp án đúng ngay, giúp người học nhớ luôn.
> … Đã hết 10 câu. Chương trình in tổng điểm là 7 trên 10, xếp loại Khá, và liệt kê đầy đủ ba câu
> em trả lời sai kèm đáp án đúng. Đúng theo yêu cầu, chương trình kết thúc sau khi in kết quả."

**Mẹo quay:** Gõ chậm rãi, dừng 1–2 giây ở màn hình kết quả để người xem đọc kịp.

---

### Cảnh 4 — Demo chức năng 2: Trắc nghiệm Anh → Việt (2:00 – 2:50)

**Hình ảnh:** Cửa sổ Command Prompt.

**Thao tác:**
1. Chạy lại `python main.py`.
2. Nhập `2`.
3. Trả lời nhanh 10 câu, lần này trả lời đúng nhiều hơn để thấy kết quả khác.
4. Dừng ở bảng kết quả.

**Lời thoại:**
> "Tương tự, đây là chức năng thứ hai. Lần này chương trình hiển thị từ tiếng Anh và ba phương án
> là nghĩa tiếng Việt. Cách trả lời và cách tính điểm giống hệt chức năng một, chỉ khác hướng câu
> hỏi. Điểm lần này là 9 trên 10, xếp loại Giỏi, và chỉ có một câu sai được liệt kê ở cuối."

---

### Cảnh 5 — Kiểm tra dữ liệu nhập (2:50 – 3:10)

**Hình ảnh:** Cửa sổ Command Prompt.

**Thao tác:**
1. Chạy lại chương trình.
2. Ở menu nhập `5` → thấy thông báo lỗi.
3. Nhập `abc` → thấy thông báo lỗi.
4. Chọn `1`, ở câu hỏi nhập `z` → thấy thông báo lỗi và được hỏi lại.
5. Nhấn `Ctrl + C` để dừng (hoặc trả lời nốt).

**Lời thoại:**
> "Chương trình kiểm tra chặt chẽ dữ liệu nhập. Nếu nhập số ngoài phạm vi hoặc chữ không hợp lệ,
> chương trình thông báo bằng dòng chữ màu vàng và yêu cầu nhập lại, không bị dừng đột ngột."

---

### Cảnh 6 — Kiểm thử tự động (3:10 – 3:25)

**Hình ảnh:** Command Prompt chạy kiểm thử.

**Thao tác:** Gõ `python -m unittest discover -s tests -v` → Enter → dừng ở dòng `OK`.

**Lời thoại:**
> "Nhóm viết 24 kiểm thử tự động bằng unittest, bao phủ dữ liệu từ vựng, hàm sinh câu hỏi, hàm
> chuẩn hoá câu trả lời và hàm chấm điểm. Kết quả là 24 trên 24 kiểm thử đạt."

---

### Cảnh 7 — Sản phẩm kèm theo (3:25 – 3:45)

**Hình ảnh:** Lần lượt mở nhanh 3 cửa sổ: lưu đồ (`04_LuuDo/luudo_tongquat.png`), báo cáo Word, file Excel.

**Lời thoại:**
> "Ngoài mã nguồn, nhóm còn có ba lưu đồ vẽ bằng draw.io, báo cáo Word đầy đủ các chương, và file
> Excel gồm bảng phân công, biểu đồ Gantt, bảng kiểm thử 24 trường hợp và mẫu phiếu khảo sát.
> Toàn bộ mã nguồn được lưu trên GitHub."

---

### Cảnh 8 — Kết thúc (3:45 – 3:55)

**Hình ảnh:** Quay lại ảnh `title_card.png`.

**Lời thoại:**
> "Hướng phát triển tiếp theo của nhóm là chuyển sang giao diện đồ họa bằng Tkinter, thêm nhiều chủ
> đề từ vựng và chức năng phát âm. Em xin cảm ơn thầy cô và các bạn đã theo dõi."

---

## 2. Xuất video với dung lượng ≤ 50 MB

1. Trong Xbox Game Bar: nhấn **Stop** → video được lưu ở `Videos\Captures`.
2. Nếu file lớn hơn 50 MB, dùng **HandBrake** (miễn phí) để nén:
   - Preset: `Fast 1080p30`
   - Video Quality: RF **26–28**
   - Audio: AAC 128 kbps
3. Kiểm tra: chuột phải tệp → Properties → xem dung lượng. Mục tiêu **20–40 MB**.
4. Đặt tên tệp theo mẫu: `DeTai9_TracNghiemTiengAnh_Nhom[X].mp4`.

## 3. Câu hỏi thường gặp khi quay

- **Chữ trong video bị mờ?** Tăng cỡ font terminal lên 20–22 và quay ở 1080p.
- **Tiếng bị rè?** Quay ở phòng yên tĩnh, đặt micro cách miệng 20–30 cm, tránh quạt gió.
- **Quên lời thoại?** In kịch bản ra giấy, hoặc quay từng cảnh riêng rồi ghép bằng CapCut.
- **Không có thời gian quay 10 câu?** Có thể dùng chế độ tự động `python main.py --demo` để quay
  nhanh hơn, nhưng nên quay ít nhất một chức năng bằng tay để chứng minh chương trình chạy thật.
