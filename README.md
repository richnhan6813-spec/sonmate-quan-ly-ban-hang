# Sonmate - Quản lý bán hàng

Các ứng dụng quản lý chạy trên Google Sheets và Google Apps Script, dùng được trên điện thoại và máy tính. Mỗi ứng dụng (lai-thieu, unicity, rentflow) gồm **một file `Code.gs` duy nhất** (đã nhúng sẵn giao diện), dán vào Apps Script là chạy.

| Thư mục | Dùng cho | Nội dung chính |
|---|---|---|
| [`lai-thieu`](lai-thieu) | Cửa hàng bán lẻ, bán sỉ (bản Lái Thiêu Fruit, dùng chung cho mọi cửa hàng) | Bán hàng, công nợ, nhập hàng, kho, thu chi, hóa đơn có mã QR chuyển khoản, gửi ảnh hóa đơn |
| [`unicity`](unicity) | Nhà phân phối Unicity | Bán hàng, kho, cho mượn và trả hàng, PV, lãi, chăm sóc khách giảm cân, nhắc liệu trình, lịch sử hoạt động |
| [`rentflow`](rentflow) | Chủ nhà trọ, nhà cho thuê (RENTFLOW – Rental Management) | Phòng theo tầng, người ở và ảnh CCCD, hợp đồng, nội quy, phiếu thu tiền điện nước có mã QR, đặt cọc, nhật ký, xuất Excel |
| [`tools`](tools) | Người quản trị | `NhanBan.gs`: bộ nhân bản file mẫu cho từng khách |

## Cài đặt nhanh

1. Tạo (hoặc mở) file Google Sheets tương ứng.
2. Vào **Tiện ích mở rộng > Apps Script**, xóa mã cũ, dán toàn bộ nội dung `Code.gs` của ứng dụng cần dùng, bấm lưu.
3. Chọn **Triển khai > Triển khai mới > Ứng dụng web**. Thực thi với tư cách: tôi. Người có quyền truy cập: bất kỳ ai. Cấp quyền khi Google hỏi.
4. Mở đường dẫn ứng dụng web. Người vào đầu tiên khi chưa có tài khoản sẽ được tạo thành quản trị viên, nên hãy thiết lập ngay.
5. Vào **Cài đặt** điền thông tin cửa hàng. Ô thanh toán nhập dạng `Techcombank - 0123456789 - NGUYEN VAN A` để hóa đơn hiện mã QR.

## Cập nhật phiên bản

Dán đè `Code.gs` mới, rồi **Triển khai > Quản lý bản triển khai > biểu tượng bút chì > Phiên bản mới > Triển khai**. Tải lại trang bằng F5.

## Lưu ý

- Dữ liệu nằm trong chính file Google Sheets của bạn. Repo này chỉ chứa mã, không chứa dữ liệu khách hàng.
- Không đưa mật khẩu, mã khóa hay đường dẫn file Google Sheets thật lên repo công khai.
- Mật khẩu người dùng được lưu dạng băm có muối trong một sheet ẩn.

## Liên hệ

Zalo: 0786319499

---
SONMATE · Designed & Developed by Sonmate  
© 2026 Sonmate. All rights reserved.
