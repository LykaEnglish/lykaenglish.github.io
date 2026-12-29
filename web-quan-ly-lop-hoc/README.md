# Web quản lý lớp học

Mã nguồn web điểm danh, nhận xét buổi học của trung tâm. Web chạy trên Google Apps Script; thư mục này chỉ lưu mã.

- `Ma.gs`: phần máy chủ.
- `Trang.html`: giao diện.
- `dung.py`: dựng mã trước khi đưa lên Apps Script.

Thông tin riêng không nằm ở đây. Tên giáo viên, trợ giảng và link file nội bộ ở Google Sheet "Profile GV"; mã truy cập ở Script Properties. Không đưa `rieng.json`, bộ thử, ảnh chụp, tên học sinh, email, số điện thoại lên kho này.

Dựng mã: tạo `rieng.json` có nội dung `{"FILE_PROFILE": "ID của sheet Profile GV"}`, rồi chạy:

    python3 dung.py thu thu thang   # bản thử, không lưu
    python3 dung.py that co thang   # trang quản lý, để "Only myself"
    python3 dung.py that gv         # link giáo viên, trợ giảng, hỏi mã
