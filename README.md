# Hưng Long Mini Mart – UI v3.1

Bản v3.1 tập trung sửa bố cục WinForms, chưa kết nối nghiệp vụ với SQL Server.

## Thay đổi
- `FrmMain`: dùng TableLayoutPanel hai cột để dành vùng riêng cho sidebar và workspace, không còn chồng lấn sidebar lên nội dung; vùng tiêu đề và nội dung được chia theo hàng.
- Dashboard: bỏ các chiều rộng cố định ở khu vực truy cập nhanh; dùng FlowLayoutPanel tự xuống dòng và các vùng bố cục lấp đầy.
- `FrmModule`: thanh công cụ tự xuống dòng khi cửa sổ hẹp; vùng bảng dữ liệu chiếm phần còn lại.
- `FrmPOS`: chia vùng bán hàng bằng SplitContainer có tỷ lệ thích ứng; thông tin hóa đơn dùng TableLayoutPanel thay cho tọa độ cố định.
- `FrmDangNhap`, `AppTheme`, `Program` và project giữ nguyên từ v3.

## Cách kiểm tra
1. Giải nén ZIP vào thư mục mới, không ghi đè v2/v3.
2. Mở `QuanLySieuThi.csproj` bằng Visual Studio.
3. Build Solution, sau đó nhấn F5.
4. Kiểm tra FrmMain và các menu trên kích thước cửa sổ hiện tại.

Lưu ý: Bản này đã được chỉnh sửa mã nguồn nhưng chưa được biên dịch/chạy kiểm chứng trong môi trường Windows/Visual Studio. Các màn hình vẫn là khung giao diện, chưa có kết nối dữ liệu thực.
