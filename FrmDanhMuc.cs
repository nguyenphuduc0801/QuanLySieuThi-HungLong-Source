
using System.Data;
using System.Drawing;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmDanhMuc : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly DataGridView grid = new();
    private readonly TextBox txtSearch = new();

    private Button btnAdd = new();
    private Button btnEdit = new();
    private Button btnReload = new();

    private bool IsAdmin => currentUser.TenVaiTro == "QuanTriVien";

    public FrmDanhMuc(AuthenticatedUser user)
    {
        currentUser = user ?? throw new ArgumentNullException(nameof(user));

        Text = "Quản lý danh mục sản phẩm";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(750, 450);

        BuildInterface();

        Load += (_, _) =>
        {
            ApplyPermissions();
            LoadCategories();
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
            Text = "QUẢN LÝ DANH MỤC SẢN PHẨM",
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
            ColumnCount = 3,
            RowCount = 2,
            Padding = new Padding(8),
            BackColor = Color.White
        };

        toolbar.ColumnStyles.Add(
           new ColumnStyle(SizeType.Percent, 34));

        toolbar.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 27));

        toolbar.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 39));

        toolbar.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 20));

        toolbar.RowStyles.Add(
            new RowStyle(SizeType.Percent, 100));

        parent.Controls.Add(toolbar, 0, 1);

        toolbar.Controls.Add(new Label
        {
            Text = "Tìm kiếm danh mục",
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Muted,
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);

        txtSearch.Dock = DockStyle.Fill;
        txtSearch.PlaceholderText = "Nhập mã hoặc tên danh mục...";
        txtSearch.Margin = new Padding(3, 4, 8, 3);

        txtSearch.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                LoadCategories();
            }
        };

        toolbar.Controls.Add(txtSearch, 0, 1);

        var searchPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            WrapContents = false,
            Margin = Padding.Empty
        };

        var btnSearch = AppTheme.MakeButton(
            "Tìm kiếm", AppTheme.Green, Color.White, 95);

        btnReload = AppTheme.MakeButton(
            "Tải lại", AppTheme.Muted, Color.White, 80);

        btnSearch.Click += (_, _) => LoadCategories();

        btnReload.Click += (_, _) =>
        {
            txtSearch.Clear();
            LoadCategories();
        };

        searchPanel.Controls.Add(btnSearch);
        searchPanel.Controls.Add(btnReload);

        toolbar.Controls.Add(searchPanel, 1, 1);

        var actionPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Margin = Padding.Empty
        };

        btnAdd = AppTheme.MakeButton(
            "Thêm", AppTheme.Green, Color.White, 125);

        btnEdit = AppTheme.MakeButton(
            "Sửa", AppTheme.GreenDark, Color.White, 115);

        btnAdd.Click += (_, _) => AddCategory();
        btnEdit.Click += (_, _) => EditCategory();

        actionPanel.Controls.Add(btnEdit);
        actionPanel.Controls.Add(btnAdd);

        toolbar.Controls.Add(actionPanel, 2, 1);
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
        grid.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;

        AppTheme.StyleGrid(grid);

        AddColumn("ma_danh_muc", "Mã danh mục", 20);
        AddColumn("ten_danh_muc", "Tên danh mục", 35);
        AddColumn("mo_ta", "Mô tả", 35);
        AddColumn("so_san_pham", "Số sản phẩm", 15);

        parent.Controls.Add(grid, 0, 2);
    }

    private void AddColumn(
        string name,
        string header,
        float weight)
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

    private void LoadCategories()
    {
        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                SELECT
                    dm.ma_danh_muc,
                    dm.ten_danh_muc,
                    dm.mo_ta,
                    COUNT(sp.ma_san_pham) AS so_san_pham
                FROM dbo.DANH_MUC dm
                LEFT JOIN dbo.SAN_PHAM sp
                    ON sp.ma_danh_muc = dm.ma_danh_muc
                WHERE
                    @keyword = N''
                    OR CONVERT(NVARCHAR(20), dm.ma_danh_muc) = @keyword
                    OR dm.ten_danh_muc LIKE @pattern
                GROUP BY
                    dm.ma_danh_muc,
                    dm.ten_danh_muc,
                    dm.mo_ta
                ORDER BY dm.ma_danh_muc;",
                connection);

            string keyword = txtSearch.Text.Trim();

            command.Parameters.Add(
                "@keyword", SqlDbType.NVarChar, 100).Value = keyword;

            command.Parameters.Add(
                "@pattern", SqlDbType.NVarChar, 102).Value =
                "%" + keyword + "%";

            var table = new DataTable();

            using var adapter = new SqlDataAdapter(command);
            adapter.Fill(table);

            grid.DataSource = table;
            grid.ClearSelection();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách danh mục.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private int? GetSelectedCategoryId()
    {
        if (grid.CurrentRow == null ||
            grid.CurrentRow.Cells["ma_danh_muc"].Value == null)
        {
            MessageBox.Show("Vui lòng chọn danh mục cần thao tác.");
            return null;
        }

        return Convert.ToInt32(
            grid.CurrentRow.Cells["ma_danh_muc"].Value);
    }

    private void AddCategory()
    {
        using var editor = new CategoryEditorForm();

        if (editor.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                INSERT INTO dbo.DANH_MUC
                    (ten_danh_muc, mo_ta)
                VALUES
                    (@name, @description);",
                connection);

            AddEditorParameters(command, editor);

            command.ExecuteNonQuery();

            MessageBox.Show(
                "Thêm danh mục thành công.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            LoadCategories();
        }
        catch (SqlException ex) when (ex.Number == 2601 || ex.Number == 2627)
        {
            MessageBox.Show(
                "Dữ liệu danh mục bị trùng.",
                "Dữ liệu trùng",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể thêm danh mục.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void EditCategory()
    {
        int? id = GetSelectedCategoryId();

        if (id == null)
            return;

        string name;
        string description;

        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                SELECT ten_danh_muc, mo_ta
                FROM dbo.DANH_MUC
                WHERE ma_danh_muc = @id;",
                connection);

            command.Parameters.Add(
                "@id", SqlDbType.Int).Value = id.Value;

            using var reader = command.ExecuteReader();

            if (!reader.Read())
            {
                MessageBox.Show("Không tìm thấy danh mục.");
                return;
            }

            name = reader.GetString(0);
            description = reader.IsDBNull(1)
                ? ""
                : reader.GetString(1);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể đọc thông tin danh mục.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return;
        }

        using var editor = new CategoryEditorForm(name, description);

        if (editor.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            using var connection = OpenConnection();

            using var command = new SqlCommand(@"
                UPDATE dbo.DANH_MUC
                SET
                    ten_danh_muc = @name,
                    mo_ta = @description
                WHERE ma_danh_muc = @id;",
                connection);

            AddEditorParameters(command, editor);

            command.Parameters.Add(
                "@id", SqlDbType.Int).Value = id.Value;

            int affected = command.ExecuteNonQuery();

            if (affected == 0)
            {
                MessageBox.Show("Danh mục không còn tồn tại.");
                return;
            }

            MessageBox.Show("Cập nhật danh mục thành công.");

            LoadCategories();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể cập nhật danh mục.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private static void AddEditorParameters(
        SqlCommand command,
        CategoryEditorForm editor)
    {
        command.Parameters.Add(
            "@name", SqlDbType.NVarChar, 150).Value =
            editor.CategoryName.Trim();

        command.Parameters.Add(
            "@description", SqlDbType.NVarChar, 255).Value =
            string.IsNullOrWhiteSpace(editor.Description)
                ? DBNull.Value
                : editor.Description.Trim();
    }
}

internal class CategoryEditorForm : Form
{
    private readonly TextBox txtName = new();
    private readonly TextBox txtDescription = new();

    public string CategoryName => txtName.Text;
    public string Description => txtDescription.Text;

    public CategoryEditorForm(
        string name = "",
        string description = "")
    {
        Text = "Thông tin danh mục";
        Size = new Size(470, 300);
        MinimumSize = new Size(470, 300);
        MaximumSize = new Size(470, 300);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        BackColor = Color.White;
        Font = AppTheme.Body;

        BuildInterface(name, description);
    }

    private void BuildInterface(
        string name,
        string description)
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(18),
            ColumnCount = 2,
            RowCount = 3,
            BackColor = Color.White
        };

        root.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 110));

        root.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 100));

        root.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 48));

        root.RowStyles.Add(
            new RowStyle(SizeType.Percent, 100));

        root.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 48));

        Controls.Add(root);

        AddField(root, "Tên danh mục *", txtName, name, 0);
        AddField(root, "Mô tả", txtDescription, description, 1);

        txtName.MaxLength = 150;
        txtDescription.MaxLength = 255;

        txtDescription.Multiline = true;
        txtDescription.ScrollBars = ScrollBars.Vertical;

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
                MessageBox.Show("Vui lòng nhập tên danh mục.");
                txtName.Focus();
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

        root.Controls.Add(buttons, 0, 2);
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
