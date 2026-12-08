# Mã nguồn – Đề tài 9

Chương trình trắc nghiệm từ vựng tiếng Anh, viết bằng **Python 3**, chỉ dùng thư viện chuẩn.

## Cấu trúc

| Tệp | Mô tả |
|---|---|
| `main.py` | Toàn bộ xử lý: menu, sinh câu hỏi, chấm điểm, in kết quả, lưu lịch sử |
| `vocabulary.py` | Kho 44 từ vựng, 6 chủ đề |
| `tests/test_quiz.py` | 24 kiểm thử tự động (unittest) |
| `run.bat` | Chạy chương trình trên Windows (tự bật UTF-8) |
| `run_demo.bat` | Chạy chế độ tự động để quay video |

## Chạy chương trình

```bash
python main.py          # chế độ bình thường
python main.py --demo   # chế độ tự động (dùng khi quay video)
```

Trên Windows có thể nháy đúp `run.bat`. Nếu chữ tiếng Việt bị lỗi, mở Command Prompt và chạy
`chcp 65001` trước, hoặc dùng `run.bat` (đã tự bật UTF-8).

## Chạy kiểm thử

```bash
python -m unittest discover -s tests -v
```

Kết quả mong đợi: `Ran 24 tests ... OK`.

## Cách chơi

1. Chọn `1` (Việt → Anh) hoặc `2` (Anh → Việt).
2. Trả lời từng câu bằng cách nhập `a`, `b` hoặc `c` (chấp nhận cả chữ hoa và dấu câu).
3. Sau 10 câu, chương trình in điểm và danh sách câu sai, sau đó thoát.

## Ghi chú kỹ thuật

- Console được cấu hình UTF-8 (`SetConsoleOutputCP(65001)`) để hiển thị tiếng Việt có dấu.
- Đề được sinh bằng `random.sample` (không trùng) và `random.shuffle` (Fisher–Yates).
- Hàm `chay_luot` nhận hàm nhập qua tham số nên có thể kiểm thử tự động và chạy demo không cần bàn phím.
- Kết quả mỗi lượt được ghi thêm vào `lich_su_ket_qua.txt` (nếu ghi được).
