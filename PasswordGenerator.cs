namespace QuanLySieuThi;

internal static class PasswordGenerator
{
    public static void MainGenerate()
    {
        string hashBanHang =
            PasswordHasher.HashPassword("NvBanHang@123");

        string hashKho =
            PasswordHasher.HashPassword("NvKho@123");

        string result =
            "nvbanhang = " + hashBanHang +
            Environment.NewLine +
            "nvkho = " + hashKho;

        System.Windows.Forms.Clipboard.SetText(result);

        System.Windows.Forms.MessageBox.Show(
            "Đã tạo 2 mã băm mật khẩu và sao chép vào Clipboard.\n" +
            "Hãy dán vào Notepad để lưu tạm hai mã băm."
        );
    }
}