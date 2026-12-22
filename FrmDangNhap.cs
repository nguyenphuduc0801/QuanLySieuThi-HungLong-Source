
using Microsoft.Data.SqlClient;
using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace QuanLySieuThi;

public class FrmDangNhap : Form
{
    private readonly TextBox txtUser = new();
    private readonly TextBox txtPass = new();
    private readonly AuthService authService = new();

    public FrmDangNhap()
    {
        Text = "Đăng nhập | Hưng Long Mini Mart";
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(880, 540);
        MinimumSize = new Size(880, 540);
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;

        // KHU VỰC THƯƠNG HIỆU BÊN TRÁI
        var left = new Panel
        {
            Dock = DockStyle.Left,
            Width = 350,
            BackColor = Color.FromArgb(10, 160, 52)
        };

        // LOGO
        string logoPath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "Assets",
            "hunglong.png"
        );

        var logo = new PictureBox
        {
            Width = 280,
            Height = 150,
            Left = 35,
            Top = 115,
            SizeMode = PictureBoxSizeMode.Zoom,
            BackColor = Color.FromArgb(10, 160, 52)
        };

        // Đọc logo, không giữ khóa file
        if (File.Exists(logoPath))
        {
            try
            {
                using var stream = new FileStream(
                    logoPath,
                    FileMode.Open,
                    FileAccess.Read,
                    FileShare.ReadWrite
                );

                using var image = Image.FromStream(stream);
                logo.Image = new Bitmap(image);
            }
            catch
            {
                // Không hiển thị thông báo kiểm tra logo
            }
        }

        left.Controls.Add(logo);

        // TÊN SIÊU THỊ
        left.Controls.Add(new Label
        {
            Text = "HƯNG LONG MINI MART",
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 15, FontStyle.Bold),
            Width = 340,
            Height = 45,
            Left = 5,
            Top = 280,
            TextAlign = ContentAlignment.MiddleCenter,
            AutoSize = false
        });

        Controls.Add(left);

        // KHUNG ĐĂNG NHẬP
        var panel = new Panel
        {
            Width = 390,
            Height = 370,
            BackColor = Color.White,
            Left = 430,
            Top = 78,
            Padding = new Padding(30)
        };

        Controls.Add(panel);

        panel.Controls.Add(new Label
        {
            Text = "Đăng nhập hệ thống",
            Font = AppTheme.Heading,
            ForeColor = AppTheme.GreenDark,
            AutoSize = true,
            Top = 18,
            Left = 30
        });

        panel.Controls.Add(new Label
        {
            Text = "Tên đăng nhập",
            Top = 82,
            Left = 30,
            AutoSize = true,
            ForeColor = AppTheme.Muted
        });

        txtUser.SetBounds(30, 108, 300, 38);
        txtUser.Font = AppTheme.Body;
        txtUser.BorderStyle = BorderStyle.FixedSingle;

        // Không điền sẵn tài khoản
        panel.Controls.Add(txtUser);

        panel.Controls.Add(new Label
        {
            Text = "Mật khẩu",
            Top = 164,
            Left = 30,
            AutoSize = true,
            ForeColor = AppTheme.Muted
        });

        txtPass.SetBounds(30, 190, 300, 38);
        txtPass.Font = AppTheme.Body;
        txtPass.BorderStyle = BorderStyle.FixedSingle;
        txtPass.UseSystemPasswordChar = true;

        panel.Controls.Add(txtPass);

        // NÚT ĐĂNG NHẬP
        var login = AppTheme.MakeButton(
            "ĐĂNG NHẬP",
            AppTheme.Green,
            Color.White,
            300
        );

        login.SetBounds(30, 260, 300, 42);
        login.Click += Login_Click;

        panel.Controls.Add(login);

        AcceptButton = login;
    }

    private void Login_Click(object? sender, EventArgs e)
    {
        string username = txtUser.Text.Trim();
        string password = txtPass.Text;

        if (string.IsNullOrWhiteSpace(username) ||
            string.IsNullOrEmpty(password))
        {
            MessageBox.Show(
                "Vui lòng nhập tên đăng nhập và mật khẩu.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            );

            return;
        }

        try
        {
            var authenticatedUser = authService.Login(username, password);

            if (authenticatedUser == null)
            {
                MessageBox.Show(
                    "Tên đăng nhập hoặc mật khẩu không đúng, " +
                    "hoặc tài khoản không hoạt động.",
                    "Đăng nhập thất bại",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                txtPass.Clear();
                txtPass.Focus();
                return;
            }

            Hide();

            using (var mainForm = new FrmMain(authenticatedUser))
            {
                mainForm.ShowDialog();
            }

            if (!IsDisposed)
            {
                txtPass.Clear();
                Show();
                txtUser.Focus();
            }
        }
        catch (SqlException)
        {
            MessageBox.Show(
                "Không thể kết nối hoặc truy vấn cơ sở dữ liệu.\n" +
                "Vui lòng kiểm tra SQL Server và chuỗi kết nối.",
                "Lỗi cơ sở dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
        catch (Exception)
        {
            MessageBox.Show(
                "Đã xảy ra lỗi trong quá trình đăng nhập.",
                "Lỗi hệ thống",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
    }
}
