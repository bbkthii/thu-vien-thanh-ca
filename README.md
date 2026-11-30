# Thư viện Thánh ca – Flask

Website quản lý bài hát trình chiếu trong Thánh lễ: Nhập lễ, Đáp ca, Dâng lễ, Hiệp lễ, Kết lễ. Có quản trị upload PPTX/MP3, phân loại theo tên/nội dung file, tạo bộ bài hát cho từng Thánh lễ, xem PPTX trên web qua PDF và tải file PowerPoint gốc.

## 1. Chạy trên máy tính (Windows)

Cần Python 3.11+ và LibreOffice (để xem trước PPTX trên web).

```powershell
py -3.11 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

Mở `.env`, thay `SECRET_KEY` và `ADMIN_PASSWORD`. Để chạy thử ở máy cá nhân, có thể để trống các biến Supabase; file được lưu trong `instance/uploads` và cơ sở dữ liệu SQLite.

```powershell
python app.py
```

Mở http://127.0.0.1:5000. Đăng nhập quản trị tại nút **Quản trị viên**.

## 2. Supabase Storage (lưu file bền vững)

1. Tạo project tại https://supabase.com.
2. Vào **Storage → New bucket**, đặt tên `thanh-ca`.
3. Có thể để bucket ở chế độ Private; ứng dụng dùng Service Role Key ở phía máy chủ để upload/download.
4. Vào **Project Settings → API** và lấy:
   - Project URL
   - `service_role` key (KHÔNG dùng `anon` key).
5. Đặt hai giá trị này vào Environment Variables trên Render:
   - `SUPABASE_URL`
   - `SUPABASE_SERVICE_ROLE_KEY`
6. Không đưa Service Role Key vào GitHub, HTML, JavaScript hoặc chia sẻ công khai.

Ứng dụng gọi Storage API phía máy chủ. File không được đưa vào repository GitHub.

## 3. Đưa mã nguồn lên GitHub

Tạo repository mới, ví dụ `thu-vien-thanh-ca`. Tại thư mục dự án:

```bash
git init
git add .
git commit -m "Initial Catholic music library"
git branch -M main
git remote add origin https://github.com/YOUR-USERNAME/thu-vien-thanh-ca.git
git push -u origin main
```

Không commit file `.env`, mật khẩu, Supabase service role key hoặc file nhạc/PPTX của bạn.

## 4. Deploy lên Render

1. Đăng nhập https://render.com và kết nối GitHub.
2. Chọn **New → Blueprint**.
3. Chọn repository `thu-vien-thanh-ca`; Render đọc cấu hình `render.yaml`.
4. Xác nhận tạo Web Service và PostgreSQL database. `render.yaml` mẫu dùng gói trả phí `starter` cho web và `basic-256mb` cho database; kiểm tra giá/khả dụng trong tài khoản trước khi xác nhận.
5. Trong Environment của Web Service, điền:
   - `ADMIN_PASSWORD`: mật khẩu quản trị mạnh.
   - `SUPABASE_URL`: Project URL Supabase.
   - `SUPABASE_SERVICE_ROLE_KEY`: service_role key.
   - `SECRET_KEY` được Render tự sinh.
   - `DATABASE_URL` được nối từ database trong Blueprint.
6. Deploy và chờ trạng thái **Live**.
7. Mở URL Render cấp, đăng nhập trang **Quản trị viên**, tải thử một PPTX và một MP3.

Nếu muốn dùng gói miễn phí hoặc cấu hình khác, chỉnh `plan` trong `render.yaml` theo gói hiện có trước khi deploy. Database miễn phí (nếu được cung cấp) có thể có giới hạn thời gian lưu; luôn kiểm tra chính sách hiện hành.

## 5. Cách dùng

- **Tải PowerPoint:** chọn nhiều file `.pptx`. Website nhận diện danh mục dựa trên tên file và văn bản trích xuất từ ba slide đầu. Có thể chọn danh mục mặc định khi upload hoặc sửa danh mục sau đó.
- **Tải nhạc:** chọn MP3/WAV/OGG/M4A. Trang chủ có nút phát; trình duyệt không cho tự phát âm thanh khi người dùng chưa tương tác.
- **Tạo bộ Thánh lễ:** nhập tên, ngày và chọn bài hát ở từng phần.
- **Trình chiếu:** bấm biểu tượng mở bài hát; website chuyển PPTX thành PDF bằng LibreOffice để hiển thị trong trình duyệt. Nút tải PPTX cho phép mở bằng PowerPoint để giữ hiệu ứng/transition.
- **Tìm kiếm:** nhập tên bài hát tại ô tìm kiếm trên trang chủ.

## 6. Lưu ý kỹ thuật và vận hành

- Render dùng Docker để cài LibreOffice. Chuyển đổi PPTX sang PDF tiêu tốn RAM/CPU; file rất lớn có thể cần tăng tài nguyên.
- Bản xem trước PDF được tạo tạm thời khi mở trang; không thay thế file PPTX gốc.
- Tệp upload trong môi trường local nằm trong `instance/uploads`. Trên Render, phải cấu hình Supabase Storage; ổ đĩa container không được xem là nơi lưu trữ bền vững.
- Database giữ metadata và danh sách bộ Thánh lễ; Supabase giữ nội dung file.
- Hãy backup database và file Storage định kỳ.
- Bản khởi đầu dùng một tài khoản quản trị chung qua `ADMIN_PASSWORD`, chưa có phân quyền nhiều người dùng, đặt lại mật khẩu, giới hạn dung lượng theo tài khoản hay nhật ký hoạt động.
- Nếu dùng nội dung âm nhạc có bản quyền, hãy đảm bảo bạn có quyền lưu trữ và phát.

## 7. Cấu trúc dự án

```text
thu_vien_thanh_ca/
├── app.py
├── requirements.txt
├── Dockerfile
├── render.yaml
├── .env.example
├── .gitignore
├── README.md
├── templates/
│   ├── base.html
│   ├── index.html
│   ├── login.html
│   ├── admin.html
│   ├── present.html
│   └── set_detail.html
└── static/
    ├── css/style.css
    └── js/main.js
```
