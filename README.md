# Hệ thống quản lý siêu thị Hưng Long Mini Mart

## 1. Giới thiệu

**Hưng Long Mini Mart** là phần mềm quản lý hoạt động bán hàng và kho hàng được xây dựng nhằm hỗ trợ các nghiệp vụ quản lý cơ bản tại cửa hàng bán lẻ. Hệ thống được phát triển bằng C# Windows Forms và sử dụng Microsoft SQL Server để lưu trữ, quản lý dữ liệu.

Đây là sản phẩm thuộc đề tài chuyên đề thực tập: **Xây dựng hệ thống thông tin quản lý kho hàng và bán hàng tại Hưng Long Mini Mart**.

## 2. Công nghệ sử dụng

- **Ngôn ngữ lập trình:** C#
- **Nền tảng giao diện:** Windows Forms (.NET)
- **Hệ quản trị cơ sở dữ liệu:** Microsoft SQL Server
- **Truy cập dữ liệu:** ADO.NET
- **Môi trường phát triển:** Visual Studio
- **Quản lý mã nguồn:** Git và GitHub

## 3. Các chức năng chính

### Quản lý bán hàng
- Tạo và xử lý hóa đơn bán hàng.
- Tìm kiếm sản phẩm và kiểm tra số lượng tồn kho.
- Hỗ trợ nhiều phương thức thanh toán.
- Quản lý thông tin khách hàng và tích lũy điểm.

### Quản lý kho hàng
- Quản lý sản phẩm và nhà cung cấp.
- Lập phiếu nhập hàng.
- Theo dõi lô hàng và hạn sử dụng.
- Kiểm kê và điều chỉnh tồn kho.
- Ghi nhận, xử lý hàng hóa bị lỗi.

### Quản lý và báo cáo
- Quản lý tài khoản và phân quyền người dùng.
- Quản lý nhân viên và khách hàng.
- Thống kê doanh thu.
- Thống kê sản phẩm bán chạy.
- Theo dõi tình hình tồn kho, hàng sắp hết và lô hàng sắp hết hạn.

## 4. Các vai trò người dùng

Hệ thống hỗ trợ ba nhóm người dùng:

- **Quản trị viên:** Quản lý hệ thống và thực hiện các nghiệp vụ được phân quyền.
- **Nhân viên bán hàng:** Thực hiện nghiệp vụ bán hàng và quản lý hóa đơn, khách hàng.
- **Nhân viên kho:** Thực hiện nghiệp vụ nhập hàng, kiểm kê và quản lý kho.

## 5. Cài đặt và chạy chương trình

1. Cài đặt Visual Studio và Microsoft SQL Server.
2. Tải mã nguồn từ repository.
3. Mở solution bằng Visual Studio.
4. Tạo cơ sở dữ liệu SQL Server theo cấu trúc và dữ liệu được cung cấp trong thư mục dự án.
5. Cập nhật chuỗi kết nối cơ sở dữ liệu trong mã nguồn cho phù hợp với máy tính đang sử dụng.
6. Build Solution và chạy chương trình.

## 6. Cấu trúc dự án

Mã nguồn được tổ chức theo các thành phần chính:

- Các Form giao diện Windows Forms.
- Các lớp xử lý nghiệp vụ.
- Các lớp truy cập và kết nối cơ sở dữ liệu.
- Các thành phần xác thực và phân quyền.
- Cơ sở dữ liệu SQL Server.

## 7. Mục đích dự án

Dự án được thực hiện trong khuôn khổ học tập và thực tập, nhằm vận dụng kiến thức về phân tích, thiết kế hệ thống thông tin, lập trình ứng dụng và quản trị cơ sở dữ liệu vào giải quyết bài toán quản lý bán hàng và kho hàng tại cửa hàng bán lẻ.