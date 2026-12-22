
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public sealed class AuthenticatedUser
{
    public int MaTaiKhoan { get; set; }
    public int MaNhanVien { get; set; }
    public int MaVaiTro { get; set; }
    public string TenDangNhap { get; set; } = "";
    public string HoTen { get; set; } = "";
    public string TenVaiTro { get; set; } = "";
}

public sealed class AuthService
{
    private readonly string connectionString =
        @"Server=localhost\SQLEXPRESS01;
          Database=QuanLySieuThi;
          Integrated Security=True;
          TrustServerCertificate=True;";

    public AuthenticatedUser? Login(string username, string password)
    {
        if (string.IsNullOrWhiteSpace(username) ||
            string.IsNullOrEmpty(password))
            return null;

        const string sql = @"
            SELECT
                TK.ma_tai_khoan,
                TK.ma_nhan_vien,
                TK.ma_vai_tro,
                TK.ten_dang_nhap,
                TK.mat_khau_hash,
                TK.trang_thai AS trang_thai_tai_khoan,
                NV.ho_ten,
                NV.trang_thai AS trang_thai_nhan_vien,
                VT.ten_vai_tro
            FROM dbo.TAI_KHOAN TK
            INNER JOIN dbo.NHAN_VIEN NV
                ON TK.ma_nhan_vien = NV.ma_nhan_vien
            INNER JOIN dbo.VAI_TRO VT
                ON TK.ma_vai_tro = VT.ma_vai_tro
            WHERE TK.ten_dang_nhap = @username;";

        using var connection = Database.GetConnection();
        using var command = new SqlCommand(sql, connection);

        command.Parameters.Add("@username",
            System.Data.SqlDbType.VarChar, 50).Value = username.Trim();

        connection.Open();

        using var reader = command.ExecuteReader();

        if (!reader.Read())
            return null;

        string accountStatus =
            reader["trang_thai_tai_khoan"].ToString() ?? "";

        string employeeStatus =
            reader["trang_thai_nhan_vien"].ToString() ?? "";

        string storedHash =
            reader["mat_khau_hash"].ToString() ?? "";

        if (accountStatus != "HoatDong" ||
            employeeStatus != "HoatDong")
            return null;

        if (!PasswordHasher.VerifyPassword(password, storedHash))
            return null;

        return new AuthenticatedUser
        {
            MaTaiKhoan = Convert.ToInt32(reader["ma_tai_khoan"]),
            MaNhanVien = Convert.ToInt32(reader["ma_nhan_vien"]),
            MaVaiTro = Convert.ToInt32(reader["ma_vai_tro"]),
            TenDangNhap = reader["ten_dang_nhap"].ToString() ?? "",
            HoTen = reader["ho_ten"].ToString() ?? "",
            TenVaiTro = reader["ten_vai_tro"].ToString() ?? ""
        };
    }
}
