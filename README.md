# Web app điểm danh hoạt động công đoàn - Railway + PostgreSQL

Bộ mã nguồn này được chuyển từ 3 file ban đầu:

- `HOẠT ĐỘNG CÔNG ĐOÀN.xlsx`: dữ liệu USERS, TO_CONG_DOAN, DOAN_VIEN, HOAT_DONG, DIEM_DANH đã được chuyển vào `data/seed-data.json`.
- `Index_sua_loi_pdf_bo_duyet(1).html`: giao diện được giữ lại và đổi cơ chế gọi API từ `google.script.run` sang `/api/...`.
- `Code_sua_loi_pdf_bo_duyet(1).gs`: nghiệp vụ được viết lại trong `server.js` để chạy bằng Node.js/Express/PostgreSQL.

## Chức năng chính

- Đăng nhập bằng tài khoản + PIN.
- Phân quyền ADMIN và TOTRUONG.
- Tổ trưởng chỉ xem/chỉnh điểm danh tổ của mình.
- Admin xem tất cả tổ, thêm hoạt động, duyệt/bỏ duyệt hoạt động.
- Hoạt động đã duyệt: tổ trưởng không sửa được.
- Tự lưu sau khoảng 0,8 giây khi tick tham gia hoặc nhập ghi chú.
- Cập nhật nhanh thống kê theo hoạt động và thống kê ma trận theo tổ.
- Quản lý giáo viên/đoàn viên: thêm, xóa mềm, khôi phục.
- Xem danh sách giáo viên tham gia theo hoạt động, theo tổ.
- Xuất Excel tổng hợp.
- Xuất PDF bảng thống kê số lượng/tỷ lệ theo tổ.
- Xuất PDF danh sách giáo viên tham gia theo từng tổ.

## Chạy thử trên máy cá nhân

Cần cài Node.js 18+ và PostgreSQL.

```bash
npm install
cp .env.example .env
# sửa DATABASE_URL trong .env theo PostgreSQL của bạn
npm start
```

Mở trình duyệt tại:

```text
http://localhost:3000
```

Tài khoản admin mặc định từ file Excel:

```text
admin / 123456
```

Các tài khoản tổ trưởng được lấy theo sheet `USERS` trong file Excel, dùng tài khoản và PIN tương ứng.

## Đưa lên GitHub

Trong thư mục dự án:

```bash
git init
git add .
git commit -m "Deploy web app cong doan railway"
git branch -M main
git remote add origin https://github.com/<ten-tai-khoan>/<ten-repo>.git
git push -u origin main
```

Hoặc tạo repository mới trên GitHub, sau đó upload toàn bộ thư mục này lên repository.

## Deploy lên Railway

1. Vào Railway và tạo project mới.
2. Chọn deploy từ GitHub repository vừa tạo.
3. Thêm dịch vụ PostgreSQL vào project.
4. Railway sẽ tự sinh biến môi trường `DATABASE_URL` cho web service.
5. Vào phần Variables của web service, thêm:

```text
SESSION_SECRET=<chuoi_bi_mat_tu_dat>
TZ=Asia/Ho_Chi_Minh
SESSION_SECONDS=21600
```

6. Deploy lại service nếu Railway chưa tự deploy.
7. Mở domain Railway cung cấp để sử dụng web app.

## Lưu ý dữ liệu

- Khi ứng dụng khởi động lần đầu, nếu bảng `users` đang trống, hệ thống sẽ tự tạo bảng và import dữ liệu từ `data/seed-data.json`.
- Nếu database đã có dữ liệu, app sẽ không tự ghi đè lại dữ liệu cũ.
- Muốn import lại từ đầu, hãy xóa các bảng trong PostgreSQL hoặc tạo database mới rồi deploy lại.
- Các file Excel/PDF xuất ra được lưu tạm trong thư mục `exports`. Trên Railway, file hệ thống là tạm thời; dữ liệu chính vẫn nằm trong PostgreSQL.

## Cấu trúc thư mục

```text
congdoan-railway/
├── data/
│   └── seed-data.json
├── exports/
├── public/
│   └── index.html
├── .env.example
├── .gitignore
├── package.json
├── Procfile
├── README.md
└── server.js
```
