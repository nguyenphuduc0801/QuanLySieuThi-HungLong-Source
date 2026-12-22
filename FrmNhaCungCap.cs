
using System.Data;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmNhaCungCap : Form
{
    private readonly AuthenticatedUser currentUser;
    private readonly DataGridView dgv = new();
    private readonly TextBox txtTimKiem = new();
    private readonly Button btnThem = new();
    private readonly Button btnSua = new();
    private readonly Button btnXemSanPham = new();

    private bool IsAdmin =>
        currentUser.TenVaiTro == "QuanTriVien";

    public FrmNhaCungCap(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "Quản lý nhà cung cấp";
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9F);
        Dock = DockStyle.Fill;

        BuildInterface();

        Load += (_, _) => LoadSuppliers();
    }

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(12),
            BackColor = Color.White
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        Controls.Add(root);

        root.Controls.Add(new Label
        {
            Text = "QUẢN LÝ NHÀ CUNG CẤP",
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI", 15F, FontStyle.Bold),
            ForeColor = Color.FromArgb(30, 85, 55),
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);

        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 8, 0, 4)
        };

        toolbar.Controls.Add(new Label
        {
            Text = "Tìm kiếm:",
            AutoSize = true,
            Margin = new Padding(0, 9, 6, 0)
        });

        txtTimKiem.Width = 260;
        txtTimKiem.PlaceholderText = "Tên, số điện thoại, email...";
        txtTimKiem.Margin = new Padding(0, 2, 12, 0);
        txtTimKiem.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                LoadSuppliers();
                e.SuppressKeyPress = true;
            }
        };

        toolbar.Controls.Add(txtTimKiem);

        var btnTim = new Button
        {
            Text = "Tìm kiếm",
            Width = 90,
            Height = 32,
            Margin = new Padding(0, 1, 8, 0)
        };
        btnTim.Click += (_, _) => LoadSuppliers();
        toolbar.Controls.Add(btnTim);

        var btnLamMoi = new Button
        {
            Text = "Làm mới",
            Width = 85,
            Height = 32,
            Margin = new Padding(0, 1, 15, 0)
        };
        btnLamMoi.Click += (_, _) =>
        {
            txtTimKiem.Clear();
            LoadSuppliers();
        };
        toolbar.Controls.Add(btnLamMoi);

        btnThem.Text = "＋ Thêm nhà cung cấp";
        btnThem.Width = 155;
        btnThem.Height = 32;
        btnThem.Margin = new Padding(0, 1, 8, 0);
        btnThem.Enabled = IsAdmin;
        btnThem.Click += (_, _) => AddSupplier();
        toolbar.Controls.Add(btnThem);

        btnSua.Text = "Sửa thông tin";
        btnSua.Width = 110;
        btnSua.Height = 32;
        btnSua.Margin = new Padding(0, 1, 8, 0);
        btnSua.Enabled = IsAdmin;
        btnSua.Click += (_, _) => EditSupplier();
        toolbar.Controls.Add(btnSua);

        btnXemSanPham.Text = "Xem sản phẩm";
        btnXemSanPham.Width = 125;
        btnXemSanPham.Height = 32;
        btnXemSanPham.Margin = new Padding(0, 1, 8, 0);
        btnXemSanPham.Click += (_, _) => ViewSupplierProducts();
        toolbar.Controls.Add(btnXemSanPham);
        root.Controls.Add(toolbar, 0, 1);

        var gridPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White
        };

        dgv.Dock = DockStyle.Fill;
        dgv.ReadOnly = true;
        dgv.AllowUserToAddRows = false;
        dgv.AllowUserToDeleteRows = false;
        dgv.AllowUserToResizeRows = false;
        dgv.MultiSelect = false;
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        dgv.AutoGenerateColumns = false;
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        dgv.RowHeadersVisible = false;
        dgv.BackgroundColor = Color.White;
        dgv.BorderStyle = BorderStyle.FixedSingle;
        dgv.ColumnHeadersHeight = 38;
        dgv.RowTemplate.Height = 34;
        dgv.EnableHeadersVisualStyles = false;

        dgv.ColumnHeadersDefaultCellStyle.BackColor =
            Color.FromArgb(30, 85, 55);
        dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        dgv.ColumnHeadersDefaultCellStyle.Font =
            new Font("Segoe UI", 9F, FontStyle.Bold);

        dgv.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "ma_ncc",
            DataPropertyName = "ma_ncc",
            HeaderText = "Mã NCC",
            FillWeight = 55
        });

        dgv.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "ten_ncc",
            DataPropertyName = "ten_ncc",
            HeaderText = "Tên nhà cung cấp",
            FillWeight = 150
        });

        dgv.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "so_dien_thoai",
            DataPropertyName = "so_dien_thoai",
            HeaderText = "Số điện thoại",
            FillWeight = 90
        });

        dgv.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "email",
            DataPropertyName = "email",
            HeaderText = "Email",
            FillWeight = 120
        });

        dgv.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "dia_chi",
            DataPropertyName = "dia_chi",
            HeaderText = "Địa chỉ",
            FillWeight = 150
        });

        dgv.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "ma_so_thue",
            DataPropertyName = "ma_so_thue",
            HeaderText = "Mã số thuế",
            FillWeight = 90
        });

        dgv.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && IsAdmin)
                EditSupplier();
        };

        gridPanel.Controls.Add(dgv);
        root.Controls.Add(gridPanel, 0, 2);
    }

    private void LoadSuppliers()
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();

            const string sql = @"
                SELECT
                    ma_ncc,
                    ten_ncc,
                    so_dien_thoai,
                    email,
                    dia_chi,
                    ma_so_thue
                FROM NHA_CUNG_CAP
                WHERE
                    @TuKhoa = ''
                    OR ten_ncc LIKE @TimKiem
                    OR ISNULL(so_dien_thoai, '') LIKE @TimKiem
                    OR ISNULL(email, '') LIKE @TimKiem
                    OR ISNULL(ma_so_thue, '') LIKE @TimKiem
                    OR CAST(ma_ncc AS varchar(20)) LIKE @TimKiem
                ORDER BY ten_ncc;
            ";

            using SqlCommand cmd = new SqlCommand(sql, conn);

            string keyword = txtTimKiem.Text.Trim();

            cmd.Parameters.Add("@TuKhoa", SqlDbType.NVarChar, 100)
                .Value = keyword;

            cmd.Parameters.Add("@TimKiem", SqlDbType.NVarChar, 210)
                .Value = "%" + keyword + "%";

            using SqlDataAdapter adapter = new SqlDataAdapter(cmd);

            DataTable table = new DataTable();
            adapter.Fill(table);

            dgv.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách nhà cung cấp.\n\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
    private void ViewSupplierProducts()
    {
        if (dgv.CurrentRow?.DataBoundItem is not DataRowView row)
        {
            MessageBox.Show(
                "Vui lòng chọn nhà cung cấp cần xem sản phẩm.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return;
        }

        int maNCC = Convert.ToInt32(row["ma_ncc"]);
        string tenNCC = row["ten_ncc"]?.ToString() ?? "";

        using var form = new SupplierProductsForm(maNCC, tenNCC);
        form.ShowDialog(this);
    }
    private void AddSupplier()
    {
        if (!IsAdmin)
            return;

        using var editor = new SupplierEditorForm();

        if (editor.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            using SqlConnection conn = Database.GetConnection();
            if (conn.State != ConnectionState.Open)
                conn.Open();

            const string sql = @"
                INSERT INTO NHA_CUNG_CAP
                (
                    ten_ncc,
                    so_dien_thoai,
                    email,
                    dia_chi,
                    ma_so_thue
                )
                VALUES
                (
                    @ten,
                    @sdt,
                    @email,
                    @diachi,
                    @masothue
                );
            ";

            using SqlCommand cmd = new SqlCommand(sql, conn);
            AddParameters(cmd, editor);

            cmd.ExecuteNonQuery();

            MessageBox.Show(
                "Đã thêm nhà cung cấp thành công.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            LoadSuppliers();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể thêm nhà cung cấp.\n\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void EditSupplier()
    {
        if (!IsAdmin)
            return;

        if (dgv.CurrentRow?.DataBoundItem is not DataRowView row)
        {
            MessageBox.Show("Vui lòng chọn nhà cung cấp cần sửa.");
            return;
        }

        int id = Convert.ToInt32(row["ma_ncc"]);

        using var editor = new SupplierEditorForm(
            row["ten_ncc"]?.ToString() ?? "",
            row["so_dien_thoai"]?.ToString() ?? "",
            row["email"]?.ToString() ?? "",
            row["dia_chi"]?.ToString() ?? "",
            row["ma_so_thue"]?.ToString() ?? ""
        );

        if (editor.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            using SqlConnection conn = Database.GetConnection();
            if (conn.State != ConnectionState.Open)
                conn.Open();

            const string sql = @"
                UPDATE NHA_CUNG_CAP
                SET
                    ten_ncc = @ten,
                    so_dien_thoai = @sdt,
                    email = @email,
                    dia_chi = @diachi,
                    ma_so_thue = @masothue
                WHERE ma_ncc = @id;
            ";

            using SqlCommand cmd = new SqlCommand(sql, conn);
            AddParameters(cmd, editor);
            cmd.Parameters.Add("@id", SqlDbType.Int).Value = id;

            int affected = cmd.ExecuteNonQuery();

            if (affected == 0)
            {
                MessageBox.Show("Nhà cung cấp không còn tồn tại.");
                return;
            }

            MessageBox.Show(
                "Đã cập nhật nhà cung cấp thành công.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            LoadSuppliers();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể cập nhật nhà cung cấp.\n\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private static void AddParameters(
        SqlCommand cmd,
        SupplierEditorForm editor)
    {
        cmd.Parameters.Add("@ten", SqlDbType.NVarChar, 150)
            .Value = editor.TenNcc.Trim();

        cmd.Parameters.Add("@sdt", SqlDbType.VarChar, 15)
            .Value = DbValue(editor.SoDienThoai);

        cmd.Parameters.Add("@email", SqlDbType.VarChar, 100)
            .Value = DbValue(editor.Email);

        cmd.Parameters.Add("@diachi", SqlDbType.NVarChar, 255)
            .Value = DbValue(editor.DiaChi);

        cmd.Parameters.Add("@masothue", SqlDbType.VarChar, 30)
            .Value = DbValue(editor.MaSoThue);
    }

    private static object DbValue(string value)
    {
        return string.IsNullOrWhiteSpace(value)
            ? DBNull.Value
            : value.Trim();
    }
    private class SupplierProductsForm : Form
    {
        private readonly int maNCC;
        private readonly DataGridView dgvSanPham = new();
        private readonly Button btnThemSanPham = new();
        private readonly Button btnXoaSanPham = new();
        public SupplierProductsForm(int id, string tenNCC)
        {
            maNCC = id;

            Text = "Danh sách sản phẩm nhà cung cấp";
            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(900, 520);
            MinimumSize = new Size(750, 400);
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9F);

            BuildInterface(tenNCC);

            Load += (_, _) => LoadProducts();
        }


        private void BuildInterface(string tenNCC)
        {
            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(12),
                BackColor = Color.White
            };

            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            Controls.Add(root);

            var headerPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.White
            };

            headerPanel.ColumnCount = 3;

            headerPanel.ColumnStyles.Clear();
            headerPanel.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 60));

            headerPanel.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 20));

            headerPanel.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 20));

            var header = new Label
            {
                Text = "SẢN PHẨM DO NHÀ CUNG CẤP: "
                       + tenNCC.ToUpper(),
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 11F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 85, 55),
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true
            };

            btnThemSanPham.Text = "+ Thêm sản phẩm";
            btnThemSanPham.Dock = DockStyle.Fill;
            btnThemSanPham.Margin = new Padding(4, 12, 4, 12);
            btnThemSanPham.Click += (_, _) => AddSupplierProduct();

            btnXoaSanPham.Text = "Xóa liên kết";
            btnXoaSanPham.Dock = DockStyle.Fill;
            btnXoaSanPham.Margin = new Padding(4, 12, 4, 12);
            btnXoaSanPham.Click += (_, _) => DeleteSupplierProduct();

            headerPanel.Controls.Add(header, 0, 0);
            headerPanel.Controls.Add(btnThemSanPham, 1, 0);
            headerPanel.Controls.Add(btnXoaSanPham, 2, 0);

            root.Controls.Add(headerPanel, 0, 0);

            dgvSanPham.Dock = DockStyle.Fill;
            dgvSanPham.ReadOnly = true;
            dgvSanPham.AllowUserToAddRows = false;
            dgvSanPham.AllowUserToDeleteRows = false;
            dgvSanPham.AllowUserToResizeRows = false;
            dgvSanPham.MultiSelect = false;
            dgvSanPham.SelectionMode =
                DataGridViewSelectionMode.FullRowSelect;
            dgvSanPham.AutoGenerateColumns = true;
            dgvSanPham.AutoSizeColumnsMode =
                DataGridViewAutoSizeColumnsMode.Fill;
            dgvSanPham.RowHeadersVisible = false;
            dgvSanPham.BackgroundColor = Color.White;
            dgvSanPham.BorderStyle = BorderStyle.FixedSingle;
            dgvSanPham.ColumnHeadersHeight = 38;
            dgvSanPham.RowTemplate.Height = 34;
            dgvSanPham.EnableHeadersVisualStyles = false;

            dgvSanPham.ColumnHeadersDefaultCellStyle.BackColor =
                Color.FromArgb(30, 85, 55);

            dgvSanPham.ColumnHeadersDefaultCellStyle.ForeColor =
                Color.White;

            dgvSanPham.ColumnHeadersDefaultCellStyle.Font =
                new Font("Segoe UI", 9F, FontStyle.Bold);

            root.Controls.Add(dgvSanPham, 0, 1);
        }

        private void AddSupplierProduct()
        {
            using var form = new Form
            {
                Text = "Thêm sản phẩm cho nhà cung cấp",
                StartPosition = FormStartPosition.CenterParent,
                Size = new Size(500, 250),
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Color.White,
                Font = new Font("Segoe UI", 9F)
            };

            var lblSanPham = new Label
            {
                Text = "Sản phẩm:",
                Location = new Point(25, 30),
                AutoSize = true
            };

            var cboSanPham = new ComboBox
            {
                Location = new Point(140, 25),
                Width = 300,
                DropDownStyle = ComboBoxStyle.DropDownList
            };

            var lblGiaNhap = new Label
            {
                Text = "Giá nhập tham khảo:",
                Location = new Point(25, 85),
                Size = new Size(145, 30),
                TextAlign = ContentAlignment.MiddleLeft
            };

            var numGiaNhap = new NumericUpDown
            {
                Location = new Point(175, 85),
                Size = new Size(265, 30),
                Maximum = 1000000000,
                DecimalPlaces = 0,
                ThousandsSeparator = true,
                Minimum = 0,
                TextAlign = HorizontalAlignment.Right
            };

            var btnLuu = new Button
            {
                Text = "Thêm",
                Location = new Point(250, 145),
                Size = new Size(90, 35),
                BackColor = Color.FromArgb(30, 85, 55),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            var btnHuy = new Button
            {
                Text = "Hủy",
                Location = new Point(350, 145),
                Size = new Size(90, 35)
            };

            form.Controls.AddRange(new Control[]
            {
        lblSanPham, cboSanPham,
        lblGiaNhap, numGiaNhap,
        btnLuu, btnHuy
            });

            try
            {
                using SqlConnection conn = Database.GetConnection();

                const string sql = @"
            SELECT
                sp.ma_san_pham,
                sp.sku + ' - ' + sp.ten_san_pham AS ten_hien_thi
            FROM SAN_PHAM sp
            WHERE sp.trang_thai = 'DangBan'
              AND NOT EXISTS
              (
                  SELECT 1
                  FROM SAN_PHAM_NCC spn
                  WHERE spn.ma_san_pham = sp.ma_san_pham
                    AND spn.ma_ncc = @MaNCC
              )
            ORDER BY sp.ten_san_pham;
        ";

                using SqlCommand cmd = new SqlCommand(sql, conn);
                cmd.Parameters.Add("@MaNCC", SqlDbType.Int).Value = maNCC;

                using SqlDataAdapter adapter = new SqlDataAdapter(cmd);
                DataTable table = new DataTable();
                adapter.Fill(table);

                cboSanPham.DataSource = table;
                cboSanPham.DisplayMember = "ten_hien_thi";
                cboSanPham.ValueMember = "ma_san_pham";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể tải sản phẩm.\n" + ex.Message);
                return;
            }

            if (cboSanPham.Items.Count == 0)
            {
                MessageBox.Show(
                    "Không còn sản phẩm phù hợp để thêm cho nhà cung cấp này.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            btnHuy.Click += (_, _) => form.Close();

            btnLuu.Click += (_, _) =>
            {
                if (cboSanPham.SelectedValue == null)
                    return;

                try
                {
                    using SqlConnection conn = Database.GetConnection();

                    if (conn.State != ConnectionState.Open)
                        conn.Open();

                    const string sql = @"
    INSERT INTO SAN_PHAM_NCC
        (ma_san_pham, ma_ncc, gia_nhap_tham_khao)
    VALUES
        (@MaSanPham, @MaNCC, @GiaNhap);
";

                    using SqlCommand cmd = new SqlCommand(sql, conn);

                    cmd.Parameters.Add("@MaSanPham", SqlDbType.Int)
                        .Value = Convert.ToInt32(cboSanPham.SelectedValue);

                    cmd.Parameters.Add("@MaNCC", SqlDbType.Int)
                        .Value = maNCC;

                    cmd.Parameters.Add("@GiaNhap", SqlDbType.Decimal)
                        .Value = numGiaNhap.Value;

                    cmd.Parameters["@GiaNhap"].Precision = 15;
                    cmd.Parameters["@GiaNhap"].Scale = 2;

                    cmd.ExecuteNonQuery();

                    MessageBox.Show(
                        "Đã thêm sản phẩm cho nhà cung cấp.",
                        "Thành công",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);

                    form.DialogResult = DialogResult.OK;
                    form.Close();
                }
                catch (SqlException ex) when (ex.Number == 2627 || ex.Number == 2601)
                {
                    MessageBox.Show("Sản phẩm này đã được liên kết với nhà cung cấp.");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        "Không thể thêm sản phẩm.\n" + ex.Message,
                        "Lỗi",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            };

            if (form.ShowDialog(this) == DialogResult.OK)
            {
                LoadProducts();
            }
        }
        private void DeleteSupplierProduct()
        {
            if (dgvSanPham.CurrentRow == null)
            {
                MessageBox.Show(
                    "Vui lòng chọn sản phẩm cần xóa khỏi nhà cung cấp.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            string sku = dgvSanPham.CurrentRow.Cells["SKU"]
                .Value?.ToString() ?? "";

            string tenSanPham = dgvSanPham.CurrentRow.Cells["Tên sản phẩm"]
                .Value?.ToString() ?? "";

            DialogResult confirm = MessageBox.Show(
                $"Bạn có chắc muốn bỏ liên kết sản phẩm:\n\n{tenSanPham} ({sku})?\n\nSản phẩm vẫn được giữ trong hệ thống.",
                "Xác nhận xóa liên kết",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirm != DialogResult.Yes)
                return;

            try
            {
                using SqlConnection conn = Database.GetConnection();

                if (conn.State != ConnectionState.Open)
                    conn.Open();

                const string sql = @"
    DELETE FROM SAN_PHAM_NCC
            WHERE ma_ncc = @MaNCC
              AND ma_san_pham = (
                  SELECT ma_san_pham
                  FROM SAN_PHAM
                  WHERE sku = @SKU
              );
        ";

                using SqlCommand cmd = new SqlCommand(sql, conn);

                cmd.Parameters.Add("@MaNCC", SqlDbType.Int).Value = maNCC;
                cmd.Parameters.Add("@SKU", SqlDbType.VarChar, 50).Value = sku;

                int affected = cmd.ExecuteNonQuery();

                if (affected > 0)
                {
                    MessageBox.Show(
                        "Đã xóa liên kết sản phẩm khỏi nhà cung cấp.",
                        "Thành công",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);

                    LoadProducts();
                }
                else
                {
                    MessageBox.Show("Không tìm thấy liên kết cần xóa.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể xóa liên kết.\n\n" + ex.Message,
                    "Lỗi",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }
        private void LoadProducts()
        {
            try
            {
                using SqlConnection conn = Database.GetConnection();

                const string sql = @"
    SELECT
        sp.sku AS [SKU],
        sp.ten_san_pham AS [Tên sản phẩm],
        sp.don_vi_tinh AS [Đơn vị tính],
        sp.gia_ban AS [Giá bán],
        spn.gia_nhap_tham_khao AS [Giá nhập tham khảo]
    FROM SAN_PHAM_NCC spn
    INNER JOIN SAN_PHAM sp
        ON sp.ma_san_pham = spn.ma_san_pham
    WHERE spn.ma_ncc = @MaNCC
    ORDER BY sp.ten_san_pham;
";

                using SqlCommand cmd = new SqlCommand(sql, conn);

                cmd.Parameters.Add("@MaNCC", SqlDbType.Int)
                    .Value = maNCC;

                using SqlDataAdapter adapter = new SqlDataAdapter(cmd);

                DataTable table = new DataTable();
                adapter.Fill(table);

                dgvSanPham.DataSource = table;

                if (dgvSanPham.Columns.Contains("Giá bán"))
                {
                    dgvSanPham.Columns["Giá bán"]
                        .DefaultCellStyle.Format = "N0";
                }

                if (dgvSanPham.Columns.Contains("Giá nhập tham khảo"))
                {
                    dgvSanPham.Columns["Giá nhập tham khảo"]
                        .DefaultCellStyle.Format = "N0";
                }

                if (table.Rows.Count == 0)
                {
                    dgvSanPham.DataSource = null;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể tải danh sách sản phẩm.\n\n" + ex.Message,
                    "Lỗi dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);

                Close();
            }
        }
    }
    private class SupplierEditorForm : Form
    {
        private readonly TextBox txtTen = new();
        private readonly TextBox txtSdt = new();
        private readonly TextBox txtEmail = new();
        private readonly TextBox txtDiaChi = new();
        private readonly TextBox txtMaSoThue = new();

        public string TenNcc => txtTen.Text;
        public string SoDienThoai => txtSdt.Text;
        public string Email => txtEmail.Text;
        public string DiaChi => txtDiaChi.Text;
        public string MaSoThue => txtMaSoThue.Text;

        public SupplierEditorForm(
            string ten = "",
            string sdt = "",
            string email = "",
            string diaChi = "",
            string maSoThue = "")
        {
            Text = string.IsNullOrWhiteSpace(ten)
                ? "Thêm nhà cung cấp"
                : "Cập nhật nhà cung cấp";

            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(480, 360);
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9F);

            txtTen.Text = ten;
            txtSdt.Text = sdt;
            txtEmail.Text = email;
            txtDiaChi.Text = diaChi;
            txtMaSoThue.Text = maSoThue;

            txtTen.MaxLength = 150;
            txtSdt.MaxLength = 15;
            txtEmail.MaxLength = 100;
            txtDiaChi.MaxLength = 255;
            txtMaSoThue.MaxLength = 30;

            BuildEditor();
        }

        private void BuildEditor()
        {
            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(18),
                ColumnCount = 2,
                RowCount = 7,
                BackColor = Color.White
            };

            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 125));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            for (int i = 0; i < 5; i++)
                layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 45));

            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            Controls.Add(layout);

            AddField(layout, 0, "Tên nhà cung cấp *", txtTen);
            AddField(layout, 1, "Số điện thoại", txtSdt);
            AddField(layout, 2, "Email", txtEmail);
            AddField(layout, 3, "Địa chỉ", txtDiaChi);
            AddField(layout, 4, "Mã số thuế", txtMaSoThue);

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft
            };

            var btnLuu = new Button
            {
                Text = "Lưu",
                Width = 90,
                Height = 32,
                DialogResult = DialogResult.None
            };

            btnLuu.Click += (_, _) =>
            {
                if (string.IsNullOrWhiteSpace(txtTen.Text))
                {
                    MessageBox.Show(
                        "Tên nhà cung cấp không được để trống.",
                        "Kiểm tra dữ liệu",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);

                    txtTen.Focus();
                    return;
                }

                if (txtSdt.Text.Trim().Length > 15)
                {
                    MessageBox.Show("Số điện thoại không hợp lệ.");
                    return;
                }

                if (!string.IsNullOrWhiteSpace(txtEmail.Text)
                    && !System.Text.RegularExpressions.Regex.IsMatch(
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

            var btnHuy = new Button
            {
                Text = "Hủy",
                Width = 90,
                Height = 32,
                DialogResult = DialogResult.Cancel
            };

            buttons.Controls.Add(btnLuu);
            buttons.Controls.Add(btnHuy);

            layout.Controls.Add(buttons, 1, 5);

            AcceptButton = btnLuu;
            CancelButton = btnHuy;
        }

        private static void AddField(
            TableLayoutPanel layout,
            int row,
            string caption,
            TextBox textbox)
        {
            layout.Controls.Add(new Label
            {
                Text = caption,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            }, 0, row);

            textbox.Dock = DockStyle.Fill;
            textbox.Margin = new Padding(3, 7, 3, 7);

            layout.Controls.Add(textbox, 1, row);
        }
    }
}
