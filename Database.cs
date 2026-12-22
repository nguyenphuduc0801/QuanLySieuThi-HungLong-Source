
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public static class Database
{
    private const string ConnectionString =
        @"Server=localhost\SQLEXPRESS01;
          Database=QuanLySieuThi_Test;
          Integrated Security=True;
          TrustServerCertificate=True;";

    public static SqlConnection GetConnection()
    {
        return new SqlConnection(ConnectionString);
    }

    public static bool TestConnection(out string message)
    {
        try
        {
            using var connection = GetConnection();
            connection.Open();

            message = "Kết nối SQL Server thành công!";
            return true;
        }
        catch (Exception ex)
        {
            message = "Không thể kết nối SQL Server: " + ex.Message;
            return false;
        }
    }
}
