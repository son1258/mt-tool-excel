# Đối soát đơn huỷ

```bash
~/Desktop/Tools/mt-tool/run.sh
```

Mở http://localhost:8502, tải lên file vifo, PVI, QTS (`.xlsx`, `.xlsm`, `.xls`). App tìm các đơn có
Provider Order Number trùng Mã tờ khai, lấy lý do huỷ của từng bên và xuất file Excel theo mẫu.

Giá trị được chép nguyên văn từ file gốc, app không sửa nội dung. File được xử lý trên máy, không gửi đi đâu.

`mau-doi-soat.xlsx` là khuôn định dạng của file xuất ra, đừng xoá.

Chạy test: `.venv/bin/python -m unittest`
