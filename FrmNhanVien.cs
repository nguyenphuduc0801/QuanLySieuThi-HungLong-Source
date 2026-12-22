
using Microsoft.Data.SqlClient;
using System.Data;

namespace QuanLySieuThi;

public class FrmNhanVien : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly DataGridView dgv = new();
    private readonly TextBox txtSearch = new();
    private readonly Label lblCount = new();

    private readonly Button btnAdd = new();
    private readonly Button btnEdit = new();
    private readonly Button btnCreateAccount = new();
    private readonly Button btnChangeRole = new();
    private readonly Button btnResetPassword = new();
    private readonly Button btnToggleEmployee = new();
    private readonly Button btnToggleAccount = new();
    private readonly Button btnReload = new();

    public FrmNhanVien(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "Quản lý nhân viên";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1250, 720);
        MinimumSize = new Size(1000, 600);
        Font = new Font("Segoe UI", 9F);
        BackColor = Color.White;

        BuildInterface();

        Load += (_, _) =>
        {
            if (currentUser.MaVaiTro != 1)
            {
                MessageBox.Show("Tài khoản không có quyền truy cập.");
                Close();
                return;
            }

            LoadEmployees();
        };
    }

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(16),
            BackColor = Color.White
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 105));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var header = new Panel { Dock = DockStyle.Fill };

        var title = new Label
        {
            Text = "QUẢN LÝ NHÂN VIÊN",
            Font = new Font("Segoe UI", 16, FontStyle.Bold),
            ForeColor = Color.FromArgb(30, 70, 55),
            AutoSize = true,
            Location = new Point(0, 12)
        };

        header.Controls.Add(title);

        var toolbar = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Padding = new Padding(0, 5, 0, 5)
        };

        toolbar.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        toolbar.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));

        var searchPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false
        };

        searchPanel.Controls.Add(new Label
        {
            Text = "Tìm kiếm:",
            AutoSize = true,
            Margin = new Padding(0, 9, 8, 0)
        });

        txtSearch.Width = 300;
        txtSearch.PlaceholderText = "Tên, mã nhân viên, tài khoản...";
        txtSearch.Margin = new Padding(0, 3, 10, 0);
        txtSearch.TextChanged += (_, _) => LoadEmployees();

        searchPanel.Controls.Add(txtSearch);

        ConfigureButton(btnReload, "Làm mới");
        btnReload.Click += (_, _) => LoadEmployees();
        searchPanel.Controls.Add(btnReload);

        var actionPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true
        };

        ConfigureButton(btnAdd, "Thêm nhân viên");
        ConfigureButton(btnEdit, "Sửa thông tin");
        ConfigureButton(btnCreateAccount, "Tạo tài khoản");
        ConfigureButton(btnChangeRole, "Đổi vai trò");
        ConfigureButton(btnResetPassword, "Đặt lại mật khẩu");
        ConfigureButton(btnToggleEmployee, "Khóa/Mở nhân viên");
        ConfigureButton(btnToggleAccount, "Khóa/Mở tài khoản");

        btnAdd.Click += (_, _) =>
        {
            AddEmployee();
        }; btnEdit.Click += (_, _) => EditEmployee();
        btnCreateAccount.Click += (_, _) => CreateAccount();
        btnChangeRole.Click += (_, _) => ChangeRole();
        btnResetPassword.Click += (_, _) => ResetPassword();
        btnToggleEmployee.Click += (_, _) => ToggleEmployee();
        btnToggleAccount.Click += (_, _) => ToggleAccount();

        actionPanel.Controls.AddRange(new Control[]
        {
            btnAdd,
            btnEdit,
            btnCreateAccount,
            btnChangeRole,
            btnResetPassword,
            btnToggleEmployee,
            btnToggleAccount
        });

        toolbar.Controls.Add(searchPanel, 0, 0);
        toolbar.Controls.Add(actionPanel, 0, 1);

        dgv.Dock = DockStyle.Fill;
        dgv.ReadOnly = true;
        dgv.AllowUserToAddRows = false;
        dgv.AllowUserToDeleteRows = false;
        dgv.MultiSelect = false;
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        dgv.RowHeadersVisible = false;
        dgv.BackgroundColor = Color.White;
        dgv.BorderStyle = BorderStyle.FixedSingle;
        dgv.EnableHeadersVisualStyles = false;
        dgv.ColumnHeadersDefaultCellStyle.BackColor =
            Color.FromArgb(30, 70, 55);
        dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        dgv.ColumnHeadersDefaultCellStyle.Font =
            new Font("Segoe UI", 9, FontStyle.Bold);
        dgv.ColumnHeadersHeight = 38;
        dgv.RowTemplate.Height = 34;
        dgv.SelectionChanged += (_, _) => UpdateButtons();

        AddColumn("MaNhanVien", "Mã NV", 55);
        AddColumn("HoTen", "Họ tên", 150);
        AddColumn("SoDienThoai", "Điện thoại", 90);
        AddColumn("Email", "Email", 130);
        AddColumn("TenDangNhap", "Tên đăng nhập", 100);
        AddColumn("TenVaiTro", "Vai trò", 110);
        AddColumn("TrangThaiNhanVien", "Trạng thái NV", 95);
        AddColumn("TrangThaiTaiKhoan", "Trạng thái TK", 95);

        var bottomPanel = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 35
        };

        lblCount.Dock = DockStyle.Left;
        lblCount.AutoSize = true;
        lblCount.Font = new Font("Segoe UI", 9, FontStyle.Bold);
        lblCount.ForeColor = Color.FromArgb(70, 80, 75);
        lblCount.Padding = new Padding(0, 8, 0, 0);

        bottomPanel.Controls.Add(lblCount);

        root.Controls.Add(header, 0, 0);
        root.Controls.Add(toolbar, 0, 1);
        root.Controls.Add(dgv, 0, 2);

        Controls.Add(root);
        Controls.Add(bottomPanel);

        UpdateButtons();
    }

    private void ConfigureButton(Button button, string text)
    {
        button.Text = text;
        button.AutoSize = true;
        button.Height = 34;
        button.FlatStyle = FlatStyle.Flat;
        button.FlatAppearance.BorderSize = 0;
        button.BackColor = Color.FromArgb(30, 100, 75);
        button.ForeColor = Color.White;
        button.Font = new Font("Segoe UI", 8.5F, FontStyle.Bold);
        button.Cursor = Cursors.Hand;
        button.Margin = new Padding(0, 2, 6, 2);
        button.Padding = new Padding(7, 0, 7, 0);
    }

    private void AddColumn(string name, string header, float fill)
    {
        dgv.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = name,
            HeaderText = header,
            DataPropertyName = name,
            FillWeight = fill,
            SortMode = DataGridViewColumnSortMode.Automatic
        });
    }

    private void LoadEmployees()
    {
        try
        {
            const string sql = @"
            SELECT
                NV.ma_nhan_vien AS MaNhanVien,
                NV.ho_ten AS HoTen,
                NV.so_dien_thoai AS SoDienThoai,
                NV.email AS Email,
                TK.ten_dang_nhap AS TenDangNhap,
                VT.ten_vai_tro AS TenVaiTro,
                NV.trang_thai AS TrangThaiNhanVien,
                TK.trang_thai AS TrangThaiTaiKhoan
            FROM dbo.NHAN_VIEN NV
            LEFT JOIN dbo.TAI_KHOAN TK
                ON TK.ma_nhan_vien = NV.ma_nhan_vien
            LEFT JOIN dbo.VAI_TRO VT
                ON VT.ma_vai_tro = TK.ma_vai_tro
            WHERE
                @keyword = ''
                OR CONVERT(VARCHAR(20), NV.ma_nhan_vien)
                    LIKE '%' + @keyword + '%'
                OR NV.ho_ten LIKE N'%' + @keyword + '%'
                OR ISNULL(TK.ten_dang_nhap, '') LIKE '%' + @keyword + '%'
                OR ISNULL(NV.so_dien_thoai, '') LIKE '%' + @keyword + '%'
            ORDER BY NV.ma_nhan_vien;";

            using var connection = Database.GetConnection();

            connection.Open();

            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add("@keyword", SqlDbType.NVarChar, 150)
                .Value = txtSearch.Text.Trim();

            using var adapter = new SqlDataAdapter(command);

            var table = new DataTable();
            adapter.Fill(table);

            dgv.DataSource = null;
            dgv.DataSource = table;

            lblCount.Text = $"Tổng số: {table.Rows.Count} nhân viên";

            UpdateButtons();

            if (table.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Kết nối SQL thành công nhưng không tìm thấy nhân viên.",
                    "Thông báo");
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Lỗi tải danh sách nhân viên:\n\n" + ex.ToString(),
                "Lỗi SQL",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private int? SelectedEmployeeId()
    {
        if (dgv.CurrentRow == null)
            return null;

        return Convert.ToInt32(
            dgv.CurrentRow.Cells["MaNhanVien"].Value);
    }

    private string SelectedValue(string column)
    {
        return dgv.CurrentRow?.Cells[column].Value?.ToString() ?? "";
    }

    private void UpdateButtons()
    {
        bool selected = dgv.CurrentRow != null
                        && !dgv.CurrentRow.IsNewRow;

        // Luôn cho phép thêm mới và tải lại
        btnAdd.Enabled = true;
        btnReload.Enabled = true;

        btnEdit.Enabled = selected;

        bool hasAccount = selected &&
            !string.IsNullOrWhiteSpace(SelectedValue("TenDangNhap"));

        btnCreateAccount.Enabled = selected && !hasAccount;
        btnChangeRole.Enabled = hasAccount;
        btnResetPassword.Enabled = hasAccount;
        btnToggleAccount.Enabled = hasAccount;
        btnToggleEmployee.Enabled = selected;
    }

    private void AddEmployee()
    {
        using var dialog = new EmployeeEditorDialog();

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        using var connection = Database.GetConnection();
        connection.Open();

        using var transaction = connection.BeginTransaction();

        try
        {
            const string insertEmployee = @"
                INSERT INTO dbo.NHAN_VIEN
                    (ho_ten, so_dien_thoai, email, dia_chi, trang_thai)
                VALUES
                    (@name, @phone, @email, @address, 'HoatDong');

                SELECT CAST(SCOPE_IDENTITY() AS INT);";

            int employeeId;

            using (var command = new SqlCommand(
                insertEmployee, connection, transaction))
            {
                AddEmployeeParameters(command, dialog);

                employeeId = Convert.ToInt32(command.ExecuteScalar());
            }

            if (dialog.CreateAccount)
            {
                const string insertAccount = @"
                    INSERT INTO dbo.TAI_KHOAN
                        (ma_nhan_vien, ma_vai_tro,
                         ten_dang_nhap, mat_khau_hash, trang_thai)
                    VALUES
                        (@employeeId, @roleId,
                         @username, @passwordHash, 'HoatDong');";

                using var command = new SqlCommand(
                    insertAccount, connection, transaction);

                command.Parameters.Add("@employeeId", SqlDbType.Int)
                    .Value = employeeId;

                command.Parameters.Add("@roleId", SqlDbType.Int)
                    .Value = dialog.RoleId;

                command.Parameters.Add("@username", SqlDbType.VarChar, 50)
                    .Value = dialog.Username.Trim();

                command.Parameters.Add("@passwordHash", SqlDbType.VarChar, 255)
                    .Value = PasswordHasher.HashPassword(dialog.Password);

                command.ExecuteNonQuery();
            }

            transaction.Commit();

            MessageBox.Show(
                "Thêm nhân viên thành công.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            LoadEmployees();
        }
        catch (Exception ex)
        {
            transaction.Rollback();

            MessageBox.Show(
                "Không thể thêm nhân viên:\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void AddEmployeeParameters(
        SqlCommand command,
        EmployeeEditorDialog dialog)
    {
        command.Parameters.Add("@name", SqlDbType.NVarChar, 100)
            .Value = dialog.EmployeeName.Trim();

        command.Parameters.Add("@phone", SqlDbType.VarChar, 15)
            .Value = DbValue(dialog.Phone);

        command.Parameters.Add("@email", SqlDbType.VarChar, 100)
            .Value = DbValue(dialog.Email);

        command.Parameters.Add("@address", SqlDbType.NVarChar, 255)
            .Value = DbValue(dialog.Address);
    }

    private object DbValue(string value)
    {
        return string.IsNullOrWhiteSpace(value)
            ? DBNull.Value
            : value.Trim();
    }

    private void EditEmployee()
    {
        int? id = SelectedEmployeeId();
        if (id == null) return;

        using var dialog = new EmployeeEditorDialog(
            SelectedValue("HoTen"),
            SelectedValue("SoDienThoai"),
            SelectedValue("Email"));

        dialog.SetAddressUnavailable();

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            const string sql = @"
                UPDATE dbo.NHAN_VIEN
                SET ho_ten = @name,
                    so_dien_thoai = @phone,
                    email = @email
                WHERE ma_nhan_vien = @id;";

            using var connection = Database.GetConnection();
            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add("@id", SqlDbType.Int).Value = id.Value;
            command.Parameters.Add("@name", SqlDbType.NVarChar, 100)
                .Value = dialog.EmployeeName.Trim();
            command.Parameters.Add("@phone", SqlDbType.VarChar, 15)
                .Value = DbValue(dialog.Phone);
            command.Parameters.Add("@email", SqlDbType.VarChar, 100)
                .Value = DbValue(dialog.Email);

            connection.Open();
            command.ExecuteNonQuery();

            MessageBox.Show("Cập nhật thông tin thành công.");
            LoadEmployees();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Không thể cập nhật:\n" + ex.Message);
        }
    }

    private void CreateAccount()
    {
        int? id = SelectedEmployeeId();
        if (id == null) return;

        if (SelectedValue("TrangThaiNhanVien") != "HoatDong")
        {
            MessageBox.Show("Chỉ có thể tạo tài khoản cho nhân viên đang hoạt động.");
            return;
        }

        using var dialog = new AccountEditorDialog();

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            const string sql = @"
                INSERT INTO dbo.TAI_KHOAN
                    (ma_nhan_vien, ma_vai_tro,
                     ten_dang_nhap, mat_khau_hash, trang_thai)
                VALUES
                    (@employeeId, @roleId,
                     @username, @passwordHash, 'HoatDong');";

            using var connection = Database.GetConnection();
            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add("@employeeId", SqlDbType.Int).Value = id.Value;
            command.Parameters.Add("@roleId", SqlDbType.Int).Value = dialog.RoleId;
            command.Parameters.Add("@username", SqlDbType.VarChar, 50)
                .Value = dialog.Username.Trim();
            command.Parameters.Add("@passwordHash", SqlDbType.VarChar, 255)
                .Value = PasswordHasher.HashPassword(dialog.Password);

            connection.Open();
            command.ExecuteNonQuery();

            MessageBox.Show("Tạo tài khoản thành công.");
            LoadEmployees();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tạo tài khoản. Có thể nhân viên đã có tài khoản hoặc tên đăng nhập đã tồn tại.\n\n"
                + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void ChangeRole()
    {
        int? id = SelectedEmployeeId();
        if (id == null) return;

        int currentRole = SelectedValue("TenVaiTro") switch
        {
            "QuanTriVien" => 1,
            "NhanVienBanHang" => 2,
            "NhanVienKho" => 3,
            _ => 0
        };

        using var dialog = new RoleDialog(currentRole);

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        using var connection = Database.GetConnection();
        connection.Open();

        using var transaction = connection.BeginTransaction();

        try
        {
            if (currentRole == 1 && dialog.RoleId != 1)
                EnsureAnotherActiveAdmin(connection, transaction, id.Value);

            const string sql = @"
                UPDATE dbo.TAI_KHOAN
                SET ma_vai_tro = @roleId
                WHERE ma_nhan_vien = @id;";

            using var command = new SqlCommand(sql, connection, transaction);

            command.Parameters.Add("@roleId", SqlDbType.Int)
                .Value = dialog.RoleId;

            command.Parameters.Add("@id", SqlDbType.Int)
                .Value = id.Value;

            command.ExecuteNonQuery();
            transaction.Commit();

            MessageBox.Show("Đổi vai trò thành công.");
            LoadEmployees();
        }
        catch (Exception ex)
        {
            transaction.Rollback();
            MessageBox.Show("Không thể đổi vai trò:\n" + ex.Message);
        }
    }

    private void ResetPassword()
    {
        int? id = SelectedEmployeeId();
        if (id == null) return;

        using var dialog = new PasswordDialog();

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            const string sql = @"
                UPDATE dbo.TAI_KHOAN
                SET mat_khau_hash = @hash
                WHERE ma_nhan_vien = @id;";

            using var connection = Database.GetConnection();
            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add("@id", SqlDbType.Int).Value = id.Value;
            command.Parameters.Add("@hash", SqlDbType.VarChar, 255)
                .Value = PasswordHasher.HashPassword(dialog.Password);

            connection.Open();
            int affected = command.ExecuteNonQuery();

            if (affected == 0)
                throw new Exception("Không tìm thấy tài khoản.");

            MessageBox.Show("Đặt lại mật khẩu thành công.");
        }
        catch (Exception ex)
        {
            MessageBox.Show("Không thể đặt lại mật khẩu:\n" + ex.Message);
        }
    }

    private void ToggleEmployee()
    {
        int? id = SelectedEmployeeId();
        if (id == null) return;

        string current = SelectedValue("TrangThaiNhanVien");
        bool activate = current == "NgungHoatDong";

        string action = activate ? "mở hoạt động" : "ngừng hoạt động";

        if (MessageBox.Show(
            $"Bạn có chắc muốn {action} nhân viên này?",
            "Xác nhận",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question) != DialogResult.Yes)
            return;

        using var connection = Database.GetConnection();
        connection.Open();

        using var transaction = connection.BeginTransaction();

        try
        {
            if (!activate)
            {
                EnsureAnotherActiveAdmin(connection, transaction, id.Value);
            }

            const string sql = @"
                UPDATE dbo.NHAN_VIEN
                SET trang_thai = @status
                WHERE ma_nhan_vien = @id;";

            using var command = new SqlCommand(sql, connection, transaction);

            command.Parameters.Add("@status", SqlDbType.VarChar, 20)
                .Value = activate ? "HoatDong" : "NgungHoatDong";

            command.Parameters.Add("@id", SqlDbType.Int).Value = id.Value;

            command.ExecuteNonQuery();
            transaction.Commit();

            MessageBox.Show("Cập nhật trạng thái nhân viên thành công.");
            LoadEmployees();
        }
        catch (Exception ex)
        {
            transaction.Rollback();
            MessageBox.Show("Không thể cập nhật trạng thái:\n" + ex.Message);
        }
    }

    private void ToggleAccount()
    {
        int? id = SelectedEmployeeId();
        if (id == null) return;

        string current = SelectedValue("TrangThaiTaiKhoan");
        bool activate = current == "NgungHoatDong";

        if (activate &&
            SelectedValue("TrangThaiNhanVien") != "HoatDong")
        {
            MessageBox.Show(
                "Nhân viên đang ngừng hoạt động. Hãy mở hoạt động nhân viên trước.");
            return;
        }

        string action = activate ? "mở tài khoản" : "khóa tài khoản";

        if (MessageBox.Show(
            $"Bạn có chắc muốn {action} này?",
            "Xác nhận",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question) != DialogResult.Yes)
            return;

        using var connection = Database.GetConnection();
        connection.Open();

        using var transaction = connection.BeginTransaction();

        try
        {
            if (!activate && SelectedValue("TenVaiTro") == "QuanTriVien")
                EnsureAnotherActiveAdmin(connection, transaction, id.Value);

            const string sql = @"
                UPDATE dbo.TAI_KHOAN
                SET trang_thai = @status
                WHERE ma_nhan_vien = @id;";

            using var command = new SqlCommand(sql, connection, transaction);

            command.Parameters.Add("@status", SqlDbType.VarChar, 20)
                .Value = activate ? "HoatDong" : "NgungHoatDong";

            command.Parameters.Add("@id", SqlDbType.Int).Value = id.Value;

            command.ExecuteNonQuery();
            transaction.Commit();

            MessageBox.Show("Cập nhật trạng thái tài khoản thành công.");
            LoadEmployees();
        }
        catch (Exception ex)
        {
            transaction.Rollback();
            MessageBox.Show("Không thể cập nhật tài khoản:\n" + ex.Message);
        }
    }

    private void EnsureAnotherActiveAdmin(
        SqlConnection connection,
        SqlTransaction transaction,
        int excludedEmployeeId)
    {
        const string sql = @"
            SELECT COUNT(*)
            FROM dbo.TAI_KHOAN TK
            INNER JOIN dbo.NHAN_VIEN NV
                ON NV.ma_nhan_vien = TK.ma_nhan_vien
            WHERE TK.ma_vai_tro = 1
              AND TK.trang_thai = 'HoatDong'
              AND NV.trang_thai = 'HoatDong'
              AND NV.ma_nhan_vien <> @id;";

        using var command = new SqlCommand(sql, connection, transaction);

        command.Parameters.Add("@id", SqlDbType.Int)
            .Value = excludedEmployeeId;

        int count = Convert.ToInt32(command.ExecuteScalar());

        if (count < 1)
        {
            throw new InvalidOperationException(
                "Không thể thực hiện vì đây là quản trị viên hoạt động cuối cùng. "
                + "Hãy đảm bảo có một quản trị viên khác đang hoạt động trước.");
        }
    }
}

// Hộp thoại thêm/sửa thông tin nhân viên
internal class EmployeeEditorDialog : Form
{
    private readonly TextBox txtName = new();
    private readonly TextBox txtPhone = new();
    private readonly TextBox txtEmail = new();
    private readonly TextBox txtAddress = new();

    private readonly CheckBox chkCreateAccount = new();
    private readonly TextBox txtUsername = new();
    private readonly TextBox txtPassword = new();
    private readonly ComboBox cboRole = new();

    public string EmployeeName => txtName.Text;
    public string Phone => txtPhone.Text;
    public string Email => txtEmail.Text;
    public string Address => txtAddress.Text;

    public bool CreateAccount => chkCreateAccount.Checked;
    public string Username => txtUsername.Text;
    public string Password => txtPassword.Text;

    public int RoleId => cboRole.SelectedIndex + 1;

    private readonly bool isEdit;

    public EmployeeEditorDialog(
        string name = "",
        string phone = "",
        string email = "")
    {
        isEdit = !string.IsNullOrEmpty(name);

        Text = isEdit ? "Sửa thông tin nhân viên" : "Thêm nhân viên";
        Size = new Size(480, isEdit ? 340 : 570);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        Font = new Font("Segoe UI", 9F);

        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(18),
            ColumnCount = 2,
            AutoScroll = true
        };

        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 125));
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        txtName.Text = name;
        txtPhone.Text = phone;
        txtEmail.Text = email;

        AddField(panel, "Họ tên *", txtName);
        AddField(panel, "Điện thoại", txtPhone);
        AddField(panel, "Email", txtEmail);

        if (!isEdit)
        {
            AddField(panel, "Địa chỉ", txtAddress);

            chkCreateAccount.Text = "Tạo tài khoản đăng nhập ngay";
            chkCreateAccount.AutoSize = true;
            chkCreateAccount.CheckedChanged += (_, _) =>
            {
                txtUsername.Enabled = chkCreateAccount.Checked;
                txtPassword.Enabled = chkCreateAccount.Checked;
                cboRole.Enabled = chkCreateAccount.Checked;
            };

            AddControl(panel, chkCreateAccount);

            txtUsername.Enabled = false;
            txtPassword.Enabled = false;
            cboRole.Enabled = false;

            txtPassword.UseSystemPasswordChar = true;

            cboRole.DropDownStyle = ComboBoxStyle.DropDownList;
            cboRole.Items.AddRange(new object[]
            {
                "Quản trị viên",
                "Nhân viên bán hàng",
                "Nhân viên kho"
            });
            cboRole.SelectedIndex = 1;

            AddField(panel, "Tên đăng nhập", txtUsername);
            AddField(panel, "Mật khẩu", txtPassword);
            AddField(panel, "Vai trò", cboRole);
        }

        txtName.MaxLength = 100;
        txtPhone.MaxLength = 15;
        txtEmail.MaxLength = 100;
        txtAddress.MaxLength = 255;
        txtUsername.MaxLength = 50;
        txtPassword.MaxLength = 100;

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 48,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(5)
        };

        var btnSave = new Button { Text = "Lưu", Width = 90, DialogResult = DialogResult.None };
        var btnCancel = new Button { Text = "Hủy", Width = 90, DialogResult = DialogResult.Cancel };

        btnSave.Click += (_, _) =>
        {
            if (string.IsNullOrWhiteSpace(EmployeeName))
            {
                MessageBox.Show("Vui lòng nhập họ tên.");
                txtName.Focus();
                return;
            }

            if (CreateAccount &&
                (string.IsNullOrWhiteSpace(Username) ||
                 string.IsNullOrWhiteSpace(Password)))
            {
                MessageBox.Show("Vui lòng nhập tên đăng nhập và mật khẩu.");
                return;
            }

            if (CreateAccount && Password.Length < 8)
            {
                MessageBox.Show("Mật khẩu phải có ít nhất 8 ký tự.");
                return;
            }

            DialogResult = DialogResult.OK;
            Close();
        };

        buttons.Controls.Add(btnSave);
        buttons.Controls.Add(btnCancel);

        Controls.Add(panel);
        Controls.Add(buttons);

        AcceptButton = btnSave;
        CancelButton = btnCancel;
    }

    public void SetAddressUnavailable()
    {
        // Chỉnh sửa hồ sơ ở phiên bản này tập trung vào họ tên,
        // điện thoại và email.
    }

    private void AddField(
        TableLayoutPanel panel,
        string label,
        Control control)
    {
        int row = panel.RowCount++;
        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 43));

        panel.Controls.Add(new Label
        {
            Text = label,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 8, 0, 0)
        }, 0, row);

        control.Dock = DockStyle.Fill;
        control.Margin = new Padding(0, 4, 0, 4);
        panel.Controls.Add(control, 1, row);
    }

    private void AddControl(TableLayoutPanel panel, Control control)
    {
        int row = panel.RowCount++;
        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
        panel.Controls.Add(control, 1, row);
    }
}

internal class AccountEditorDialog : Form
{
    private readonly TextBox txtUsername = new();
    private readonly TextBox txtPassword = new();
    private readonly ComboBox cboRole = new();

    public string Username => txtUsername.Text;
    public string Password => txtPassword.Text;
    public int RoleId => cboRole.SelectedIndex + 1;

    public AccountEditorDialog()
    {
        Text = "Tạo tài khoản";
        Size = new Size(420, 300);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;

        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(18),
            ColumnCount = 2
        };

        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 115));
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        txtUsername.MaxLength = 50;
        txtPassword.MaxLength = 100;
        txtPassword.UseSystemPasswordChar = true;

        cboRole.DropDownStyle = ComboBoxStyle.DropDownList;
        cboRole.Items.AddRange(new object[]
        {
            "Quản trị viên",
            "Nhân viên bán hàng",
            "Nhân viên kho"
        });
        cboRole.SelectedIndex = 1;

        AddField(panel, "Tên đăng nhập", txtUsername);
        AddField(panel, "Mật khẩu", txtPassword);
        AddField(panel, "Vai trò", cboRole);

        var btnSave = new Button
        {
            Text = "Tạo tài khoản",
            Dock = DockStyle.Bottom,
            Height = 38
        };

        btnSave.Click += (_, _) =>
        {
            if (string.IsNullOrWhiteSpace(Username) ||
                string.IsNullOrWhiteSpace(Password))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ thông tin.");
                return;
            }

            if (Password.Length < 8)
            {
                MessageBox.Show("Mật khẩu phải có ít nhất 8 ký tự.");
                return;
            }

            DialogResult = DialogResult.OK;
            Close();
        };

        Controls.Add(panel);
        Controls.Add(btnSave);
        AcceptButton = btnSave;
    }

    private void AddField(
        TableLayoutPanel panel,
        string label,
        Control control)
    {
        int row = panel.RowCount++;
        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));

        panel.Controls.Add(new Label
        {
            Text = label,
            AutoSize = true,
            Anchor = AnchorStyles.Left
        }, 0, row);

        control.Dock = DockStyle.Fill;
        panel.Controls.Add(control, 1, row);
    }
}

internal class RoleDialog : Form
{
    private readonly ComboBox cboRole = new();

    public int RoleId => cboRole.SelectedIndex + 1;

    public RoleDialog(int currentRole)
    {
        Text = "Thay đổi vai trò";
        Size = new Size(370, 180);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;

        cboRole.DropDownStyle = ComboBoxStyle.DropDownList;
        cboRole.Items.AddRange(new object[]
        {
            "Quản trị viên",
            "Nhân viên bán hàng",
            "Nhân viên kho"
        });

        cboRole.SelectedIndex = Math.Max(0, currentRole - 1);
        cboRole.Dock = DockStyle.Top;

        var btnSave = new Button
        {
            Text = "Lưu vai trò",
            Dock = DockStyle.Bottom,
            Height = 38
        };

        btnSave.Click += (_, _) =>
        {
            DialogResult = DialogResult.OK;
            Close();
        };

        Controls.Add(cboRole);
        Controls.Add(btnSave);
    }
}

internal class PasswordDialog : Form
{
    private readonly TextBox txtPassword = new();
    public string Password => txtPassword.Text;

    public PasswordDialog()
    {
        Text = "Đặt lại mật khẩu";
        Size = new Size(390, 170);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;

        var label = new Label
        {
            Text = "Mật khẩu mới (ít nhất 8 ký tự):",
            Dock = DockStyle.Top,
            Height = 30
        };

        txtPassword.Dock = DockStyle.Top;
        txtPassword.UseSystemPasswordChar = true;
        txtPassword.MaxLength = 100;

        var btnSave = new Button
        {
            Text = "Cập nhật mật khẩu",
            Dock = DockStyle.Bottom,
            Height = 38
        };

        btnSave.Click += (_, _) =>
        {
            if (Password.Length < 8)
            {
                MessageBox.Show("Mật khẩu phải có ít nhất 8 ký tự.");
                return;
            }

            DialogResult = DialogResult.OK;
            Close();
        };

        Controls.Add(txtPassword);
        Controls.Add(label);
        Controls.Add(btnSave);
        AcceptButton = btnSave;
    }
}
