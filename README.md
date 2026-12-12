# THỐNG KÊ SẢN LƯỢNG & TIẾN ĐỘ PM1 / PM2 (Desktop)

Phần mềm chạy trên máy tính (trình duyệt Chrome / Edge, hoạt động hoàn toàn offline), tự động nhận diện và tổng hợp thống kê sản lượng từ file xuất PM của nhà máy **PM1** hoặc **PM2** (không phụ thuộc tên file) theo đúng logic của `1.Loc SL.xlsm`.

## Tính năng chính
- **Tự nhận diện PM1 / PM2:**
  - **PM1:** Ghi chú Ca `A, B, C` (hoặc chia ca `30A+70B`...), cột `CA` là `CA1, CA2, CA3`.
  - **PM2:** Ghi chú Ca `A2, B2, C2` (hoặc chia ca `30A2+70B2`...), cột `CA` là `1, 2, 3`.
- **Tổng hợp chuẩn Excel `SL PM2`:** Quy đổi ngày sản xuất thực theo mốc `07:00 SA`, tách sản lượng chia ca và tự lùi ngày khi ca trước thuộc ca 1 (`CA1` / `1`).
- **Tiến độ chi tiết:** Hai cột `TĐ SL` và `TĐ TG` hiển thị 1 chữ số thập phân (VD: `3,6%`, `3,3%`), cùng tỷ lệ hoàn thành kế hoạch lũy kế và tăng/giảm theo ngày.
- **Biểu đồ & Phân loại:** Bảng cơ cấu theo từng Ca hiển thị thêm **SL giấy mỏng (≤ 125)** và **SL giấy dày (> 125)**, kèm biểu đồ sản lượng ngày và bảng theo loại giấy/định lượng.
- **Xuất & In:** Copy bảng trực tiếp sang Excel, xuất file `.xlsx`, hoặc In / Xuất PDF.

## Cách sử dụng trên máy tính
1. Mở trực tiếp file `index.html` (hoặc chạy `Mo-Phan-Mem-PM2.bat`) bằng Chrome/Edge.
2. Kéo & thả hoặc bấm **Chọn file xuất PM (.xls)** để nạp file của PM1 hoặc PM2.
3. Kiểm tra/chỉnh **Kế hoạch SL tháng** (lưu riêng cho từng nhà máy PM1 và PM2), chọn khoảng **Từ ngày** (mặc định là ngày 1 khi nạp file) và **Tính đến ngày** nếu cần tổng hợp theo giai đoạn.
