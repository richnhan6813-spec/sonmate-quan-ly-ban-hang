# Lái Thiêu Fruit - Quản lý bán hàng

Một file `Code.gs` duy nhất. Tên cửa hàng, địa chỉ, điện thoại và ngân hàng nhập trong mục Cài đặt của ứng dụng, nên dùng được cho mọi cửa hàng.

Ứng dụng bán hàng, công nợ, nhập hàng và tồn kho trên Google Sheets.

- Bán hàng, lưu phiếu, giá vốn bình quân, lãi lỗ
- Công nợ khách hàng và nhà cung cấp, điều chỉnh công nợ
- Hóa đơn mẫu hiện đại có mã QR VietQR, in, lưu PDF, gửi ảnh cho khách
- Phiếu bán mẫu cũ vẫn giữ nguyên
- Sửa phiếu bán khi xuất nhầm hàng: đổi hàng, số lượng, giá, khách, ngày, cước. Công nợ và tồn kho tự tính lại, có ghi nhật ký (chỉ quản trị)
- Phân quyền quản trị và nhân viên, nhật ký thao tác
- Sao lưu, xóa dữ liệu có kiểm soát, xuất Excel
- Mục Trợ giúp trong ứng dụng

Cài đặt xem README ở thư mục gốc. Sheet cần có sẵn các tab: Sản phẩm, Nhập hàng, Bán hàng, Phiếu thu, Phiếu chi, Điều chỉnh kho, Khách hàng, Nhà cung cấp (xem hàm `onOpen` và các hàm đọc dữ liệu trong `Code.gs`).
