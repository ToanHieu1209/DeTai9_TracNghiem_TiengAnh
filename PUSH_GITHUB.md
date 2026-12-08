# Hướng dẫn đưa mã nguồn lên GitHub

Tiêu chí CLO3 yêu cầu "có lưu trữ và trao đổi dữ liệu với các thành viên trên GitHub". Gói bài nộp
đã có sẵn repo git cục bộ (đã commit), tệp `.gitignore` và workflow kiểm thử tự động. Chỉ cần đẩy
lên GitHub theo các bước sau.

## Bước 1. Tạo repository trên GitHub

1. Đăng nhập https://github.com → bấm **New repository**.
2. Điền:
   - Repository name: `trac-nghiem-tieng-anh` (hoặc tên khác tuỳ ý)
   - Description: `Đề tài 9 - Chương trình trả lời câu hỏi trắc nghiệm tiếng Anh (Nhập môn lập trình)`
   - Chọn **Public** (để giảng viên xem được) — hoặc **Private** và mời giảng viên vào.
   - **Không** tick "Add a README file" (vì đã có README).
3. Bấm **Create repository**, rồi copy đường dẫn dạng `https://github.com/<tài-khoản>/trac-nghiem-tieng-anh.git`.

## Bước 2. Đẩy mã nguồn từ máy lên

Mở Command Prompt tại thư mục gói bài nộp (thư mục chứa `README.md`) và chạy:

```bash
git remote remove origin 2>nul
git remote add origin https://github.com/<tài-khoản>/trac-nghiem-tieng-anh.git
git branch -M main
git push -u origin main
```

Nếu GitHub yêu cầu đăng nhập, dùng **Personal Access Token** (Settings → Developer settings →
Personal access tokens → Tokens (classic) → Generate new token, chọn quyền `repo`). Dán token vào
ô mật khẩu.

## Bước 3. Kiểm tra

- Mở lại trang repository, phải thấy đủ các thư mục `01_Source`, `02_BaoCao`, `03_Excel`, `04_LuuDo`, `05_Video`.
- Vào tab **Actions** → workflow `Python tests` phải chạy xanh (workflow tự chạy 24 kiểm thử mỗi lần push).
- Thêm giảng viên làm collaborator nếu repository để **Private**: Settings → Collaborators → Add people.

## Bước 4. Duy trì trao đổi nhóm trên GitHub

Để có minh chứng "trao đổi dữ liệu với các thành viên":

1. Mỗi thành viên tạo nhánh riêng khi sửa: `git checkout -b ten-thanh-vien/chuc-nang`.
2. Tạo **Pull Request** khi hoàn thành, nhờ thành viên khác review rồi mới merge.
3. Dùng tab **Issues** ghi lại các lỗi cần sửa (ví dụ: "Lỗi hiển thị tiếng Việt trên CMD").
4. Chụp ảnh trang commit/PR/issue đưa vào báo cáo nếu giảng viên yêu cầu minh chứng.

## Ghi chú

- Repo cục bộ đã có sẵn 1 commit gốc. Nếu muốn lịch sử commit đẹp hơn, chia nhỏ theo từng giai đoạn:
  ```bash
  git add 01_Source && git commit -m "feat: chương trình trắc nghiệm 2 chức năng"
  git add 04_LuuDo  && git commit -m "docs: thêm 3 lưu đồ draw.io"
  git add 02_BaoCao 03_Excel && git commit -m "docs: báo cáo Word và sổ tay nhóm"
  ```
- Không đưa các tệp rác vào repo: `__pycache__/`, `lich_su_ket_qua.txt`, tệp `~$...docx` (đã có trong `.gitignore`).
