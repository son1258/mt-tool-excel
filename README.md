# Đối soát đơn huỷ

```bash
~/Desktop/Tools/mt-tool/run.sh
```

Mở http://localhost:8502, chọn bộ file (vifo + PVI + QTS hoặc vifo + PVI 1 + PVI 2) rồi tải lên (`.xlsx`, `.xlsm`, `.xls`). App tìm các đơn có
Provider Order Number trùng cột “Mã tờ khai” hoặc “Mã tờ khai PVI”, lấy lý do huỷ và xuất file Excel theo mẫu.

Giá trị được chép nguyên văn từ file gốc, app không sửa nội dung. Khi chạy bằng `run.sh`, file chỉ được xử lý trên máy.

Khi deploy, bắt buộc đặt `APP_PASSWORD` (ít nhất 16 ký tự) trong Secrets, thiếu thì app không mở.

`mau-doi-soat.xlsx` là khuôn định dạng của file xuất ra, đừng xoá.

Chạy test: `.venv/bin/python -m unittest`
