
using System.Data;
using System.Drawing;
using System.Text.RegularExpressions;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmKhachHang : Form
{
    private readonly string tenVaiTro;

    private readonly DataGridView grid = new();
    private readonly TextBox txtSearch = new();
    private readonly ComboBox cmbStatus = new();

    private readonly Button btnAdd = new();
    private readonly Button btnEdit = new();
    private readonly Button btnToggle = new();

    private bool IsAdmin => tenVaiTro == "QuanTriVien";

    public FrmKhachHang(AuthenticatedUser user)
    {
        ArgumentNullException.ThrowIfNull(user);

        tenVaiTro = user.TenVaiTro;

        Text = "Quản lý khách hàng";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(850, 550);

        BuildInterface();

        Load += (_, _) =>
        {
            ApplyPermissions();
            LoadCustomers();
        };
    }

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(12),
            BackColor = AppTheme.Canvas
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 90));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        Controls.Add(root);

        var title = new Label
        {
            Text = "QUẢN LÝ KHÁCH HÀNG",
            Dock = DockStyle.Fill,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark,
            TextAlign = ContentAlignment.MiddleLeft
        };

        root.Controls.Add(title, 0, 0);

        BuildToolbar(root);
        BuildGrid(root);
    }

    private void BuildToolbar(TableLayoutPanel parent)
    {
        var toolbar = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 2,
            Padding = new Padding(8),
            BackColor = Color.White
        };

        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 17));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 18));

        toolbar.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
        toolbar.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        parent.Controls.Add(toolbar, 0, 1);

        toolbar.Controls.Add(new Label
        {
            Text = "Tìm kiếm khách hàng",
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Muted,
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);

        toolbar.Controls.Add(new Label
        {
            Text = "Trạng thái",
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Muted,
            TextAlign = ContentAlignment.MiddleLeft
        }, 1, 0);

        txtSearch.Dock = DockStyle.Fill;
        txtSearch.PlaceholderText = "Mã khách hàng, họ tên, số điện thoại...";
        txtSearch.Margin = new Padding(3, 4, 8, 3);

        txtSearch.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                LoadCustomers();
            }
        };

        toolbar.Controls.Add(txtSearch, 0, 1);

        cmbStatus.Dock = DockStyle.Fill;
        cmbStatus.DropDownStyle = ComboBoxStyle.DropDownList;

        cmbStatus.Items.AddRange(new object[]
        {
            "Tất cả",
            "HoatDong",
            "NgungHoatDong"
        });

        cmbStatus.SelectedIndex = 0;
        cmbStatus.Margin = new Padding(3, 4, 8, 3);
        cmbStatus.SelectedIndexChanged += (_, _) => LoadCustomers();

        toolbar.Controls.Add(cmbStatus, 1, 1);

        var actions = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0)
        };

        var btnSearch = AppTheme.MakeButton(
            "Tìm", AppTheme.Green, Color.White, 65);

        var btnReload = AppTheme.MakeButton(
            "Tải lại", AppTheme.Muted, Color.White, 75);

        btnSearch.Click += (_, _) => LoadCustomers();

        btnReload.Click += (_, _) =>
        {
            txtSearch.Clear();
            cmbStatus.SelectedIndex = 0;
            LoadCustomers();
        };

        actions.Controls.Add(btnSearch);
        actions.Controls.Add(btnReload);

        toolbar.Controls.Add(actions, 2, 1);

        var management = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0)
        };

        btnAdd.Text = "Thêm";
        btnEdit.Text = "Sửa";
        btnToggle.Text = "Đổi trạng thái";

        StyleActionButton(btnAdd);
        StyleActionButton(btnEdit);
        StyleActionButton(btnToggle);

        btnAdd.Click += (_, _) => AddCustomer();
        btnEdit.Click += (_, _) => EditCustomer();
        btnToggle.Click += (_, _) => ToggleCustomerStatus();

        management.Controls.Add(btnAdd);
        management.Controls.Add(btnEdit);
        management.Controls.Add(btnToggle);

        toolbar.Controls.Add(management, 3, 1);
    }

    private static void StyleActionButton(Button button)
    {
        button.Width = 85;
        button.Height = 34;
        button.Margin = new Padding(2);
        button.FlatStyle = FlatStyle.Flat;
        button.FlatAppearance.BorderSize = 0;
        button.BackColor = AppTheme.Green;
        button.ForeColor = Color.White;
        button.Cursor = Cursors.Hand;
        button.Font = AppTheme.Body;
    }

    private void BuildGrid(TableLayoutPanel parent)
    {
        grid.Dock = DockStyle.Fill;
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AutoGenerateColumns = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.RowHeadersVisible = false;
        grid.BackgroundColor = Color.White;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

        AppTheme.StyleGrid(grid);

        AddColumn("ma_khach_hang", "Mã KH", 55);
        AddColumn("ho_ten", "Họ tên", 125);
        AddColumn("so_dien_thoai", "Số điện thoại", 95);
        AddColumn("email", "Email", 110);
        AddColumn("dia_chi", "Địa chỉ", 130);
        AddColumn("tong_diem", "Điểm tích lũy", 85);
        AddColumn("ngay_tao", "Ngày tạo", 105);
        AddColumn("trang_thai", "Trạng thái", 90);

        grid.Columns["tong_diem"]!.DefaultCellStyle.Format = "N0";
        grid.Columns["tong_diem"]!.DefaultCellStyle.Alignment =
            DataGridViewContentAlignment.MiddleRight;

        parent.Controls.Add(grid, 0, 2);
    }

    private void AddColumn(string name, string header, float weight)
    {
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = name,
            DataPropertyName = name,
            HeaderText = header,
            FillWeight = weight,
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.Automatic
        });
    }

    private void ApplyPermissions()
    {
        btnAdd.Visible = IsAdmin;
        btnEdit.Visible = IsAdmin;
        btnToggle.Visible = IsAdmin;
    }

    private static SqlConnection OpenConnection()
    {
        var connection = Database.GetConnection();

        try
        {
            if (connection.State != ConnectionState.Open)
                connection.Open();

            return connection;
        }
        catch
        {
            connection.Dispose();
            throw;
        }
    }

    private void LoadCustomers()
    {
        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
SELECT
    kh.ma_khach_hang,
    kh.ho_ten,
    kh.so_dien_thoai,
    kh.email,
    kh.dia_chi,

    ISNULL(d.tong_diem, 0) AS tong_diem,

    kh.ngay_tao,
    kh.trang_thai

FROM dbo.KHACH_HANG kh

OUTER APPLY
(
    SELECT
        SUM(
            CASE
                WHEN gd.loai_giao_dich IN ('TichDiem', 'DieuChinhTang')
                    THEN CAST(gd.so_diem AS BIGINT)

                WHEN gd.loai_giao_dich IN ('SuDung', 'DieuChinhGiam')
                    THEN -CAST(gd.so_diem AS BIGINT)

                ELSE 0
            END
        ) AS tong_diem

    FROM dbo.GIAO_DICH_DIEM gd
    WHERE gd.ma_khach_hang = kh.ma_khach_hang

) d

WHERE
    (
        @keyword = N''
        OR CONVERT(VARCHAR(20), kh.ma_khach_hang) = @keyword
        OR kh.ho_ten LIKE @pattern
        OR kh.so_dien_thoai LIKE @pattern
    )
    AND
    (
        @status = N'Tất cả'
        OR kh.trang_thai = @status
    )

ORDER BY kh.ma_khach_hang DESC;",
                connection);

            string keyword = txtSearch.Text.Trim();

            command.Parameters.Add(
                "@keyword", SqlDbType.NVarChar, 200).Value = keyword;

            command.Parameters.Add(
                "@pattern", SqlDbType.NVarChar, 202).Value =
                "%" + keyword + "%";

            command.Parameters.Add(
                "@status", SqlDbType.NVarChar, 20).Value =
                cmbStatus.SelectedItem?.ToString() ?? "Tất cả";

            var table = new DataTable();

            using var adapter = new SqlDataAdapter(command);
            adapter.Fill(table);

            grid.DataSource = table;
            grid.ClearSelection();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách khách hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private int? GetSelectedCustomerId()
    {
        if (grid.CurrentRow == null ||
            grid.CurrentRow.Cells["ma_khach_hang"].Value == null)
        {
            MessageBox.Show("Vui lòng chọn khách hàng.");
            return null;
        }

        return Convert.ToInt32(
            grid.CurrentRow.Cells["ma_khach_hang"].Value);
    }

    private void AddCustomer()
    {
        using var editor = new CustomerEditorForm();

        if (editor.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                INSERT INTO dbo.KHACH_HANG
                    (ho_ten, so_dien_thoai, email, dia_chi)
                VALUES
                    (@name, @phone, @email, @address);",
                connection);

            AddEditorParameters(command, editor);

            command.ExecuteNonQuery();

            MessageBox.Show(
                "Thêm khách hàng thành công.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            LoadCustomers();
        }
        catch (SqlException ex) when (ex.Number == 2601 || ex.Number == 2627)
        {
            MessageBox.Show(
                "Số điện thoại này đã được sử dụng bởi khách hàng khác.",
                "Dữ liệu trùng",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể thêm khách hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void EditCustomer()
    {
        int? id = GetSelectedCustomerId();

        if (id == null)
            return;

        string name;
        string phone;
        string email;
        string address;

        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                SELECT ho_ten, so_dien_thoai, email, dia_chi
                FROM dbo.KHACH_HANG
                WHERE ma_khach_hang = @id;",
                connection);

            command.Parameters.Add(
                "@id", SqlDbType.Int).Value = id.Value;

            using var reader = command.ExecuteReader();

            if (!reader.Read())
            {
                MessageBox.Show("Không tìm thấy khách hàng.");
                return;
            }

            name = reader.GetString(0);
            phone = reader.IsDBNull(1) ? "" : reader.GetString(1);
            email = reader.IsDBNull(2) ? "" : reader.GetString(2);
            address = reader.IsDBNull(3) ? "" : reader.GetString(3);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể đọc thông tin khách hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return;
        }

        using var editor = new CustomerEditorForm(
            name, phone, email, address);

        if (editor.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                UPDATE dbo.KHACH_HANG
                SET
                    ho_ten = @name,
                    so_dien_thoai = @phone,
                    email = @email,
                    dia_chi = @address
                WHERE ma_khach_hang = @id;",
                connection);

            AddEditorParameters(command, editor);

            command.Parameters.Add(
                "@id", SqlDbType.Int).Value = id.Value;

            int affected = command.ExecuteNonQuery();

            if (affected == 0)
            {
                MessageBox.Show("Khách hàng không còn tồn tại.");
                return;
            }

            MessageBox.Show("Cập nhật khách hàng thành công.");

            LoadCustomers();
        }
        catch (SqlException ex) when (ex.Number == 2601 || ex.Number == 2627)
        {
            MessageBox.Show(
                "Số điện thoại này đã được sử dụng bởi khách hàng khác.",
                "Dữ liệu trùng",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể cập nhật khách hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void ToggleCustomerStatus()
    {
        int? id = GetSelectedCustomerId();

        if (id == null)
            return;

        string? currentStatus = grid.CurrentRow?
            .Cells["trang_thai"].Value?.ToString();

        if (currentStatus == null)
            return;

        string newStatus = currentStatus == "HoatDong"
            ? "NgungHoatDong"
            : "HoatDong";

        string message = newStatus == "NgungHoatDong"
            ? "Bạn có chắc muốn ngừng hoạt động khách hàng này?"
            : "Bạn có chắc muốn kích hoạt lại khách hàng này?";

        if (MessageBox.Show(
            message,
            "Xác nhận",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question) != DialogResult.Yes)
        {
            return;
        }

        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                UPDATE dbo.KHACH_HANG
                SET trang_thai = @status
                WHERE ma_khach_hang = @id;",
                connection);

            command.Parameters.Add(
                "@status", SqlDbType.VarChar, 20).Value = newStatus;

            command.Parameters.Add(
                "@id", SqlDbType.Int).Value = id.Value;

            int affected = command.ExecuteNonQuery();

            if (affected == 0)
            {
                MessageBox.Show("Khách hàng không còn tồn tại.");
                return;
            }

            MessageBox.Show("Cập nhật trạng thái thành công.");

            LoadCustomers();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể cập nhật trạng thái.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private static void AddEditorParameters(
        SqlCommand command,
        CustomerEditorForm editor)
    {
        command.Parameters.Add(
            "@name", SqlDbType.NVarChar, 100).Value =
            editor.CustomerName.Trim();

        command.Parameters.Add(
            "@phone", SqlDbType.VarChar, 15).Value =
            string.IsNullOrWhiteSpace(editor.Phone)
                ? DBNull.Value
                : editor.Phone.Trim();

        command.Parameters.Add(
            "@email", SqlDbType.VarChar, 100).Value =
            string.IsNullOrWhiteSpace(editor.Email)
                ? DBNull.Value
                : editor.Email.Trim();

        command.Parameters.Add(
            "@address", SqlDbType.NVarChar, 255).Value =
            string.IsNullOrWhiteSpace(editor.Address)
                ? DBNull.Value
                : editor.Address.Trim();
    }
}

internal class CustomerEditorForm : Form
{
    private readonly TextBox txtName = new();
    private readonly TextBox txtPhone = new();
    private readonly TextBox txtEmail = new();
    private readonly TextBox txtAddress = new();

    public string CustomerName => txtName.Text;
    public string Phone => txtPhone.Text;
    public string Email => txtEmail.Text;
    public string Address => txtAddress.Text;

    public CustomerEditorForm(
        string name = "",
        string phone = "",
        string email = "",
        string address = "")
    {
        Text = "Thông tin khách hàng";
        Size = new Size(460, 380);
        MinimumSize = new Size(460, 380);
        MaximumSize = new Size(460, 380);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        BackColor = Color.White;
        Font = AppTheme.Body;

        BuildInterface(name, phone, email, address);
    }

    private void BuildInterface(
        string name,
        string phone,
        string email,
        string address)
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(18),
            ColumnCount = 2,
            RowCount = 6,
            BackColor = Color.White
        };

        root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 115));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        for (int i = 0; i < 4; i++)
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));

        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 45));

        Controls.Add(root);

        AddField(root, "Họ tên *", txtName, name, 0);
        AddField(root, "Số điện thoại", txtPhone, phone, 1);
        AddField(root, "Email", txtEmail, email, 2);
        AddField(root, "Địa chỉ", txtAddress, address, 3);

        txtName.MaxLength = 100;
        txtPhone.MaxLength = 15;
        txtEmail.MaxLength = 100;
        txtAddress.MaxLength = 255;

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false
        };

        var btnSave = AppTheme.MakeButton(
            "Lưu", AppTheme.Green, Color.White, 90);

        var btnCancel = AppTheme.MakeButton(
            "Hủy", AppTheme.Muted, Color.White, 90);

        btnSave.Click += (_, _) =>
        {
            if (string.IsNullOrWhiteSpace(txtName.Text))
            {
                MessageBox.Show("Vui lòng nhập họ tên khách hàng.");
                txtName.Focus();
                return;
            }

            if (!string.IsNullOrWhiteSpace(txtEmail.Text) &&
                !Regex.IsMatch(
                    txtEmail.Text.Trim(),
                    @"^[^@\s]+@[^@\s]+\.[^@\s]+$"))
            {
                MessageBox.Show("Địa chỉ email không hợp lệ.");
                txtEmail.Focus();
                return;
            }

            DialogResult = DialogResult.OK;
            Close();
        };

        btnCancel.Click += (_, _) =>
        {
            DialogResult = DialogResult.Cancel;
            Close();
        };

        buttons.Controls.Add(btnCancel);
        buttons.Controls.Add(btnSave);

        root.Controls.Add(buttons, 0, 5);
        root.SetColumnSpan(buttons, 2);
    }

    private static void AddField(
        TableLayoutPanel parent,
        string label,
        TextBox input,
        string value,
        int row)
    {
        parent.Controls.Add(new Label
        {
            Text = label,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.Black
        }, 0, row);

        input.Text = value;
        input.Dock = DockStyle.Fill;
        input.Margin = new Padding(3, 8, 3, 8);

        parent.Controls.Add(input, 1, row);
    }
}
