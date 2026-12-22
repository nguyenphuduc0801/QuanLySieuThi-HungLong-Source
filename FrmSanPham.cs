
using System.Data;
using System.Globalization;
using Microsoft.Data.SqlClient;
using ClosedXML.Excel;
using System.IO;
using Microsoft.VisualBasic.FileIO;

namespace QuanLySieuThi;

public class FrmSanPham : Form
{
    private readonly string tenVaiTro;
    private readonly bool coQuyenSua;

    private readonly TextBox txtTimKiem = new();
    private readonly TextBox txtSku = new();
    private readonly TextBox txtTen = new();
    private readonly TextBox txtDonVi = new();
    private readonly TextBox txtGia = new();
    private readonly TextBox txtTonKhoToiThieu = new();
    private readonly ComboBox cboDanhMuc = new();
    private readonly ComboBox cboTrangThai = new();

    private readonly DataGridView grid = new();

    private readonly Button btnThem = new();
    private readonly Button btnLuu = new();
    private readonly Button btnSua = new();
    private readonly Button btnNgungBan = new();
    private readonly Button btnLamMoi = new();
    private readonly Button btnHuy = new();

    private readonly Button btnNhapExcel = new();
    private int? maSanPhamDangChon;
    private bool dangThemMoi;

    public FrmSanPham(string vaiTro)
    {
        tenVaiTro = vaiTro;
        coQuyenSua = tenVaiTro == "QuanTriVien";

        Text = "Quản lý sản phẩm";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;

        BuildInterface();
        LoadCategories();
        LoadProducts();
        SetEditMode(false);
    }

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0),
            Margin = Padding.Empty
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 145));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        Controls.Add(root);

        var heading = new Label
        {
            Text = "DANH SÁCH SẢN PHẨM",
            Dock = DockStyle.Fill,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark,
            TextAlign = ContentAlignment.MiddleLeft
        };

        root.Controls.Add(heading, 0, 0);

        // Khu vực nhập thông tin sản phẩm
        var editor = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 2,
            BackColor = Color.White,
            Padding = new Padding(10),
            Margin = new Padding(0, 0, 0, 6)
        };

        for (int i = 0; i < 4; i++)
            editor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));

        editor.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
        editor.RowStyles.Add(new RowStyle(SizeType.Percent, 50));

        AddEditorField(editor, "SKU", txtSku, 0, 0);
        AddEditorField(editor, "Tên sản phẩm", txtTen, 1, 0);
        AddEditorField(editor, "Đơn vị tính", txtDonVi, 2, 0);
        AddEditorField(editor, "Giá bán", txtGia, 3, 0);

        cboDanhMuc.DropDownStyle = ComboBoxStyle.DropDownList;
        cboDanhMuc.Dock = DockStyle.Fill;
        AddEditorField(editor, "Danh mục", cboDanhMuc, 0, 1);

        // ComboBox hiển thị tiếng Việt, ánh xạ bằng chỉ số:
        // 0 = DangBan, 1 = NgungBan
        cboTrangThai.DropDownStyle = ComboBoxStyle.DropDownList;
        cboTrangThai.Dock = DockStyle.Fill;
        cboTrangThai.Items.Clear();
        cboTrangThai.Items.Add("Đang bán");
        cboTrangThai.Items.Add("Ngưng bán");
        cboTrangThai.SelectedIndex = 0;

        AddEditorField(editor, "Trạng thái", cboTrangThai, 1, 1);
        AddEditorField(editor, "Tồn kho tối thiểu", txtTonKhoToiThieu, 2, 1);
        var note = new Label
        {
            Text = coQuyenSua
                ? "Quản trị viên: được thêm, sửa và thay đổi trạng thái sản phẩm."
                : "Tài khoản hiện tại chỉ được xem và tìm kiếm sản phẩm.",
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Muted,
            TextAlign = ContentAlignment.MiddleLeft,
            AutoEllipsis = true
        };

        editor.Controls.Add(note, 3, 1);

        root.Controls.Add(editor, 0, 1);

        // Khu vực nút chức năng và tìm kiếm
        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            WrapContents = true,
            Padding = new Padding(5),
            Margin = Padding.Empty
        };

        txtTimKiem.Width = 190;
        txtTimKiem.PlaceholderText = "Nhập mã SP, SKU hoặc tên sản phẩm...";
        txtTimKiem.Margin = new Padding(4, 5, 4, 4);
        txtTimKiem.TextChanged += (_, _) => LoadProducts();

        toolbar.Controls.Add(txtTimKiem);

        btnLamMoi.Text = "Làm mới";
        StyleButton(btnLamMoi, Color.FromArgb(235, 239, 235), AppTheme.Ink);
        btnLamMoi.Click += (_, _) =>
        {
            txtTimKiem.Clear();
            LoadCategories();
            LoadProducts();
            ClearEditor();
        };
        toolbar.Controls.Add(btnLamMoi);

        btnThem.Text = "Thêm mới";
        StyleButton(btnThem, AppTheme.Green, Color.White);
        btnThem.Click += (_, _) => StartAdd();
        toolbar.Controls.Add(btnThem);

        btnSua.Text = "Chỉnh sửa";
        StyleButton(btnSua, AppTheme.Yellow, AppTheme.Ink);
        btnSua.Click += (_, _) => StartEdit();
        toolbar.Controls.Add(btnSua);

        btnLuu.Text = "Lưu";
        StyleButton(btnLuu, AppTheme.Green, Color.White);
        btnLuu.Click += (_, _) => SaveProduct();
        toolbar.Controls.Add(btnLuu);

        btnHuy.Text = "Hủy";
        StyleButton(btnHuy, Color.FromArgb(235, 239, 235), AppTheme.Ink);
        btnHuy.Click += (_, _) =>
        {
            dangThemMoi = false;
            SetEditMode(false);
            ClearEditor();
        };
        toolbar.Controls.Add(btnHuy);

        btnNgungBan.Text = "Đổi trạng thái";
        StyleButton(btnNgungBan, AppTheme.Red, Color.White);
        btnNgungBan.Click += (_, _) => ToggleStatus();
        toolbar.Controls.Add(btnNgungBan);
        btnNhapExcel.Text = "Nhập Excel/CSV";
        StyleButton(btnNhapExcel, AppTheme.GreenDark, Color.White);
        btnNhapExcel.Width = 125;
        btnNhapExcel.Visible = coQuyenSua;
        btnNhapExcel.Click += (_, _) => ImportProducts();
        toolbar.Controls.Add(btnNhapExcel);
        root.Controls.Add(toolbar, 0, 2);

        // Bảng dữ liệu
        grid.Dock = DockStyle.Fill;
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.MultiSelect = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        grid.AutoGenerateColumns = true;

        AppTheme.StyleGrid(grid);

        grid.SelectionChanged += (_, _) => SelectProduct();

        root.Controls.Add(grid, 0, 3);
    }

    private void AddEditorField(
        TableLayoutPanel parent,
        string caption,
        Control input,
        int column,
        int row)
    {
        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(4),
            BackColor = Color.White
        };

        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 22));
        panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        panel.Controls.Add(new Label
        {
            Text = caption,
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Muted,
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);

        input.Dock = DockStyle.Fill;
        panel.Controls.Add(input, 0, 1);

        parent.Controls.Add(panel, column, row);
    }

    private void StyleButton(Button button, Color back, Color fore)
    {
        button.Width = 95;
        button.Height = 34;
        button.BackColor = back;
        button.ForeColor = fore;
        button.FlatStyle = FlatStyle.Flat;
        button.FlatAppearance.BorderSize = 0;
        button.Cursor = Cursors.Hand;
        button.Margin = new Padding(4);
    }

    private void LoadCategories()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            using var command = new SqlCommand(
                @"SELECT ma_danh_muc, ten_danh_muc
                  FROM DANH_MUC
                  ORDER BY ten_danh_muc",
                connection);

            using var adapter = new SqlDataAdapter(command);
            var table = new DataTable();
            adapter.Fill(table);

            cboDanhMuc.DataSource = null;
            cboDanhMuc.DisplayMember = "ten_danh_muc";
            cboDanhMuc.ValueMember = "ma_danh_muc";
            cboDanhMuc.DataSource = table;

            if (table.Rows.Count > 0)
                cboDanhMuc.SelectedIndex = 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được danh mục sản phẩm.\n" + ex.Message,
                "Lỗi cơ sở dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }


    private void LoadProducts()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            string sql = @"
            SELECT
                sp.ma_san_pham,
                sp.sku,
                sp.ten_san_pham,
                dm.ten_danh_muc,
                sp.don_vi_tinh,
                sp.gia_ban,
                sp.ton_kho_toi_thieu,
                sp.trang_thai,
                sp.ma_danh_muc,
                CASE
                    WHEN sp.trang_thai = 'DangBan' THEN N'Đang bán'
                    WHEN sp.trang_thai = 'NgungBan' THEN N'Ngưng bán'
                    ELSE sp.trang_thai
                END AS trang_thai_hien_thi
            FROM SAN_PHAM sp
            INNER JOIN DANH_MUC dm
                ON sp.ma_danh_muc = dm.ma_danh_muc
            WHERE
                @keyword = ''
                OR CAST(sp.ma_san_pham AS VARCHAR(20)) LIKE @pattern
                OR sp.sku LIKE @pattern
                OR sp.ten_san_pham LIKE @pattern
            ORDER BY sp.ma_san_pham DESC";

            using var command = new SqlCommand(sql, connection);

            string keyword = txtTimKiem.Text.Trim();

            command.Parameters.Add("@keyword", SqlDbType.NVarChar, 300)
                .Value = keyword;

            command.Parameters.Add("@pattern", SqlDbType.NVarChar, 310)
                .Value = "%" + keyword + "%";

            using var adapter = new SqlDataAdapter(command);
            var table = new DataTable();
            adapter.Fill(table);

            grid.DataSource = null;
            grid.DataSource = table;

            // Tiêu đề cột
            grid.Columns["ma_san_pham"].HeaderText = "Mã SP";
            grid.Columns["sku"].HeaderText = "SKU";
            grid.Columns["ten_san_pham"].HeaderText = "Tên sản phẩm";
            grid.Columns["ten_danh_muc"].HeaderText = "Danh mục";
            grid.Columns["don_vi_tinh"].HeaderText = "Đơn vị";
            grid.Columns["gia_ban"].HeaderText = "Giá bán";
            grid.Columns["ton_kho_toi_thieu"].HeaderText = "Tồn tối thiểu";
            grid.Columns["trang_thai_hien_thi"].HeaderText = "Trạng thái";

            // Ẩn các cột dữ liệu nội bộ
            grid.Columns["trang_thai"].Visible = false;
            grid.Columns["ma_danh_muc"].Visible = false;

            // Định dạng dữ liệu
            grid.Columns["gia_ban"].DefaultCellStyle.Format = "N0";
            grid.Columns["ton_kho_toi_thieu"].DefaultCellStyle.Format = "N3";

            // Cố định thứ tự các cột hiển thị
            grid.Columns["ma_san_pham"].DisplayIndex = 0;
            grid.Columns["sku"].DisplayIndex = 1;
            grid.Columns["ten_san_pham"].DisplayIndex = 2;
            grid.Columns["ten_danh_muc"].DisplayIndex = 3;
            grid.Columns["don_vi_tinh"].DisplayIndex = 4;
            grid.Columns["gia_ban"].DisplayIndex = 5;
            grid.Columns["ton_kho_toi_thieu"].DisplayIndex = 6;
            grid.Columns["trang_thai_hien_thi"].DisplayIndex = 7;

            grid.ClearSelection();
            maSanPhamDangChon = null;
            SetEditMode(false);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được danh sách sản phẩm.\n" + ex.Message,
                "Lỗi cơ sở dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }


    private void SelectProduct()
    {
        if (grid.CurrentRow == null ||
            grid.CurrentRow.IsNewRow ||
            grid.CurrentRow.DataBoundItem is not DataRowView row)
            return;

        maSanPhamDangChon = Convert.ToInt32(row["ma_san_pham"]);

        if (dangThemMoi)
            return;

        txtSku.Text = row["sku"].ToString();
        txtTen.Text = row["ten_san_pham"].ToString();
        txtDonVi.Text = row["don_vi_tinh"].ToString();

        txtGia.Text = Convert.ToDecimal(row["gia_ban"])
            .ToString(CultureInfo.CurrentCulture);
        txtTonKhoToiThieu.Text =
            Convert.ToDecimal(row["ton_kho_toi_thieu"])
                .ToString("0.000", CultureInfo.CurrentCulture);

        cboDanhMuc.SelectedValue =
            Convert.ToInt32(row["ma_danh_muc"]);

        // Đọc mã trạng thái gốc từ SQL, không đọc cột hiển thị.
        string trangThai = row["trang_thai"].ToString() ?? "";

        cboTrangThai.SelectedIndex =
            trangThai == "NgungBan" ? 1 : 0;

        SetEditMode(false);
    }

    private void StartAdd()
    {
        if (!coQuyenSua)
            return;

        dangThemMoi = true;
        maSanPhamDangChon = null;

        grid.ClearSelection();
        ClearEditor();
        txtTonKhoToiThieu.Text = "5";
        SetEditMode(true);
        cboTrangThai.SelectedIndex = 0;
        txtSku.Focus();
    }

    private void StartEdit()
    {
        if (!coQuyenSua)
            return;

        if (maSanPhamDangChon == null)
        {
            MessageBox.Show("Vui lòng chọn sản phẩm cần chỉnh sửa.");
            return;
        }

        dangThemMoi = false;
        SetEditMode(true);
        txtSku.Focus();
    }

    private void SaveProduct()
    {
        if (!coQuyenSua)
            return;

        string sku = txtSku.Text.Trim();
        string ten = txtTen.Text.Trim();
        string donVi = txtDonVi.Text.Trim();

        if (sku.Length == 0 || ten.Length == 0 || donVi.Length == 0)
        {
            MessageBox.Show(
                "Vui lòng nhập đầy đủ SKU, tên sản phẩm và đơn vị tính.");
            return;
        }

        if (sku.Length > 50 || ten.Length > 300 || donVi.Length > 40)
        {
            MessageBox.Show("Thông tin nhập vượt quá độ dài cho phép.");
            return;
        }

        if (!decimal.TryParse(
            txtGia.Text.Trim(),
            NumberStyles.Number,
            CultureInfo.CurrentCulture,
            out decimal gia) || gia < 0)
        {
            MessageBox.Show(
                "Giá bán không hợp lệ. Giá phải lớn hơn hoặc bằng 0.");
            return;
        }

        if (gia > 9999999999999.99m)
        {
            MessageBox.Show(
                "Giá bán vượt quá giới hạn của cơ sở dữ liệu.");
            return;
        }
        if (!decimal.TryParse(
    txtTonKhoToiThieu.Text.Trim(),
    NumberStyles.Number,
    CultureInfo.CurrentCulture,
    out decimal tonKhoToiThieu)
    || tonKhoToiThieu < 0
    || tonKhoToiThieu > 999999999999999.999m)
        {
            MessageBox.Show(
                "Tồn kho tối thiểu không hợp lệ. Vui lòng nhập số lớn hơn hoặc bằng 0.",
                "Dữ liệu không hợp lệ",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            txtTonKhoToiThieu.Focus();
            return;
        }
        if (cboDanhMuc.SelectedValue == null ||
            !int.TryParse(
                cboDanhMuc.SelectedValue.ToString(),
                out int maDanhMuc))
        {
            MessageBox.Show("Vui lòng chọn danh mục sản phẩm.");
            return;
        }

        // Chuyển nội dung tiếng Việt thành mã trạng thái SQL.
        string trangThai = cboTrangThai.SelectedIndex == 1
            ? "NgungBan"
            : "DangBan";

        try
        {
            using var connection = Database.GetConnection();
            connection.Open();


            string sql;

            if (dangThemMoi)
            {
                sql = @"
        INSERT INTO SAN_PHAM
        (
            ma_danh_muc,
            sku,
            ten_san_pham,
            don_vi_tinh,
            gia_ban,
            ton_kho_toi_thieu,
            trang_thai
        )
        VALUES
        (
            @maDanhMuc,
            @sku,
            @ten,
            @donVi,
            @gia,
            @tonKhoToiThieu,
            @trangThai
        )";
            }
            else
            {
                if (maSanPhamDangChon == null)
                {
                    MessageBox.Show("Không xác định được sản phẩm cần cập nhật.");
                    return;
                }

                sql = @"
        UPDATE SAN_PHAM
        SET
            ma_danh_muc = @maDanhMuc,
            sku = @sku,
            ten_san_pham = @ten,
            don_vi_tinh = @donVi,
            gia_ban = @gia,
            ton_kho_toi_thieu = @tonKhoToiThieu,
            trang_thai = @trangThai
        WHERE ma_san_pham = @maSanPham";
            }

            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add("@maDanhMuc", SqlDbType.Int)
                .Value = maDanhMuc;

            command.Parameters.Add("@sku", SqlDbType.VarChar, 50)
                .Value = sku;

            command.Parameters.Add("@ten", SqlDbType.NVarChar, 300)
                .Value = ten;

            command.Parameters.Add("@donVi", SqlDbType.NVarChar, 40)
                .Value = donVi;

            var giaParameter = command.Parameters.Add("@gia", SqlDbType.Decimal);
            giaParameter.Precision = 15;
            giaParameter.Scale = 2;
            giaParameter.Value = gia;

            var tonKhoParameter = command.Parameters.Add(
                "@tonKhoToiThieu", SqlDbType.Decimal);
            tonKhoParameter.Precision = 18;
            tonKhoParameter.Scale = 3;
            tonKhoParameter.Value = tonKhoToiThieu;

            command.Parameters.Add("@trangThai", SqlDbType.VarChar, 20)
                .Value = trangThai;

            if (!dangThemMoi)
            {
                command.Parameters.Add("@maSanPham", SqlDbType.Int)
                    .Value = maSanPhamDangChon.Value;
            }

            int affected = command.ExecuteNonQuery();

            if (affected == 0)
            {
                MessageBox.Show(
                    "Không có sản phẩm nào được cập nhật.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            MessageBox.Show(
                dangThemMoi
                    ? "Thêm sản phẩm thành công."
                    : "Cập nhật sản phẩm thành công.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            dangThemMoi = false;
            LoadProducts();
            ClearEditor();
            SetEditMode(false);

        }
        catch (SqlException ex) when (ex.Number == 2601 || ex.Number == 2627)
        {
            MessageBox.Show(
                "SKU đã tồn tại. Vui lòng nhập SKU khác.",
                "Dữ liệu bị trùng",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (SqlException ex) when (ex.Number == 547)
        {
            MessageBox.Show(
                "Không thể lưu do dữ liệu liên quan không hợp lệ.",
                "Vi phạm ràng buộc dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không lưu được sản phẩm.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void ToggleStatus()
    {
        if (!coQuyenSua)
            return;

        if (maSanPhamDangChon == null)
        {
            MessageBox.Show("Vui lòng chọn sản phẩm.");
            return;
        }

        if (grid.CurrentRow?.DataBoundItem is not DataRowView row)
            return;

        // Lấy trạng thái gốc từ dữ liệu SQL.
        string trangThaiCu = row["trang_thai"].ToString() ?? "";

        string trangThaiMoi =
            trangThaiCu == "DangBan"
                ? "NgungBan"
                : "DangBan";

        string tenTrangThaiMoi =
            trangThaiMoi == "DangBan"
                ? "Đang bán"
                : "Ngưng bán";

        DialogResult result = MessageBox.Show(
            $"Bạn có chắc muốn chuyển sản phẩm này sang trạng thái {tenTrangThaiMoi}?",
            "Xác nhận thay đổi",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question);

        if (result != DialogResult.Yes)
            return;

        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            using var command = new SqlCommand(
                @"UPDATE SAN_PHAM
                  SET trang_thai = @trangThai
                  WHERE ma_san_pham = @maSanPham",
                connection);

            command.Parameters.Add("@trangThai", SqlDbType.VarChar, 20)
                .Value = trangThaiMoi;

            command.Parameters.Add("@maSanPham", SqlDbType.Int)
                .Value = maSanPhamDangChon.Value;

            int affected = command.ExecuteNonQuery();

            if (affected == 0)
            {
                MessageBox.Show("Không tìm thấy sản phẩm cần đổi trạng thái.");
                return;
            }

            LoadProducts();
            ClearEditor();
            SetEditMode(false);

            MessageBox.Show(
                $"Đã chuyển sản phẩm sang trạng thái {tenTrangThaiMoi}.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thay đổi được trạng thái.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void ImportProducts()
    {
        if (!coQuyenSua)
            return;

        using var dialog = new OpenFileDialog
        {
            Title = "Chọn danh sách sản phẩm",
            Filter = "Tệp Excel và CSV|*.xlsx;*.csv|Excel|*.xlsx|CSV|*.csv",
            FilterIndex = 1
        };

        if (dialog.ShowDialog() != DialogResult.OK)
            return;

        try
        {
            DataTable data = ReadImportFile(dialog.FileName);

            if (data.Rows.Count == 0)
            {
                MessageBox.Show("File không có dữ liệu sản phẩm.");
                return;
            }

            // Lấy SKU đã tồn tại
            var existingSkus = new HashSet<string>(
                StringComparer.OrdinalIgnoreCase);

            using (var connection = Database.GetConnection())
            {
                connection.Open();

                using var command = new SqlCommand(
                    "SELECT sku FROM SAN_PHAM", connection);

                using var reader = command.ExecuteReader();

                while (reader.Read())
                    existingSkus.Add(reader.GetString(0).Trim());
            }

            // Lấy danh mục hợp lệ
            var categories = new HashSet<int>();

            using (var connection = Database.GetConnection())
            {
                connection.Open();

                using var command = new SqlCommand(
                    "SELECT ma_danh_muc FROM DANH_MUC", connection);

                using var reader = command.ExecuteReader();

                while (reader.Read())
                    categories.Add(reader.GetInt32(0));
            }

            // Kiểm tra dữ liệu
            var validRows = new List<DataRow>();
            var seenSkus = new HashSet<string>(
                StringComparer.OrdinalIgnoreCase);

            var preview = data.Clone();
            preview.Columns.Add("KetQua", typeof(string));

            foreach (DataRow row in data.Rows)
            {
                string sku = row["SKU"].ToString()!.Trim();
                string ten = row["TenSanPham"].ToString()!.Trim();
                string donVi = row["DonVi"].ToString()!.Trim();

                string giaText = row["GiaBan"].ToString()!.Trim();
                string danhMucText = row["MaDanhMuc"].ToString()!.Trim();
                string tonText = row["TonKhoToiThieu"].ToString()!.Trim();

                string loi = "";

                if (sku.Length == 0 || ten.Length == 0 || donVi.Length == 0)
                    loi = "Thiếu SKU, tên hoặc đơn vị";

                else if (sku.Length > 50 || ten.Length > 300 || donVi.Length > 40)
                    loi = "Thông tin vượt quá độ dài cho phép";

                else if (existingSkus.Contains(sku))
                    loi = "SKU đã tồn tại trong hệ thống";

                else if (!seenSkus.Add(sku))
                    loi = "SKU bị trùng trong file";

                else if (!TryImportDecimal(giaText, out decimal gia)
                         || gia < 0 || gia > 9999999999999.99m)
                    loi = "Giá bán không hợp lệ";

                else if (!int.TryParse(danhMucText, out int maDanhMuc)
                         || !categories.Contains(maDanhMuc))
                    loi = "Mã danh mục không tồn tại";

                else if (tonText.Length > 0 &&
                         (!TryImportDecimal(tonText, out decimal ton)
                          || ton < 0 || ton > 999999999999999.999m))
                    loi = "Tồn kho tối thiểu không hợp lệ";

                DataRow previewRow = preview.NewRow();

                foreach (DataColumn column in data.Columns)
                    previewRow[column.ColumnName] = row[column.ColumnName];

                previewRow["KetQua"] =
                    loi.Length == 0 ? "Hợp lệ" : loi;

                preview.Rows.Add(previewRow);

                if (loi.Length == 0)
                    validRows.Add(row);
            }

            ShowImportPreview(preview, validRows);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không đọc được file.\n" + ex.Message,
                "Lỗi nhập dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private bool TryImportDecimal(string value, out decimal result)
    {
        return decimal.TryParse(
            value,
            NumberStyles.Number,
            CultureInfo.CurrentCulture,
            out result)
            ||
            decimal.TryParse(
                value,
                NumberStyles.Number,
                CultureInfo.InvariantCulture,
                out result);
    }

    private DataTable ReadImportFile(string filePath)
    {
        string[] headers =
        {
        "SKU",
        "TenSanPham",
        "DonVi",
        "GiaBan",
        "MaDanhMuc",
        "TonKhoToiThieu"
    };

        var table = new DataTable();

        foreach (string header in headers)
            table.Columns.Add(header, typeof(string));

        if (Path.GetExtension(filePath).Equals(
            ".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            using var workbook = new XLWorkbook(filePath);
            var sheet = workbook.Worksheet(1);

            var headerMap = new Dictionary<string, int>(
                StringComparer.OrdinalIgnoreCase);

            var firstRow = sheet.FirstRowUsed();

            if (firstRow == null)
                return table;

            foreach (var cell in firstRow.CellsUsed())
                headerMap[cell.GetString().Trim()] = cell.Address.ColumnNumber;

            foreach (string header in headers)
            {
                if (!headerMap.ContainsKey(header))
                    throw new Exception("Thiếu cột: " + header);
            }

            foreach (var excelRow in sheet.RowsUsed().Skip(1))
            {
                DataRow row = table.NewRow();

                foreach (string header in headers)
                {
                    row[header] = excelRow
                        .Cell(headerMap[header])
                        .GetFormattedString()
                        .Trim();
                }

                table.Rows.Add(row);
            }
        }
        else
        {
            using var parser = new TextFieldParser(
                filePath, System.Text.Encoding.UTF8);

            parser.TextFieldType = FieldType.Delimited;
            parser.HasFieldsEnclosedInQuotes = true;

            string? firstLine = File.ReadLines(filePath).FirstOrDefault();

            if (string.IsNullOrWhiteSpace(firstLine))
                return table;

            char delimiter = firstLine.Count(c => c == ';') >
                             firstLine.Count(c => c == ',')
                             ? ';' : ',';

            parser.SetDelimiters(delimiter.ToString());

            string[]? fileHeaders = parser.ReadFields();

            if (fileHeaders == null)
                return table;

            var headerMap = new Dictionary<string, int>(
                StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < fileHeaders.Length; i++)
                headerMap[fileHeaders[i].Trim()] = i;

            foreach (string header in headers)
            {
                if (!headerMap.ContainsKey(header))
                    throw new Exception("Thiếu cột: " + header);
            }

            while (!parser.EndOfData)
            {
                string[]? fields = parser.ReadFields();

                if (fields == null)
                    continue;

                DataRow row = table.NewRow();

                foreach (string header in headers)
                {
                    int index = headerMap[header];

                    row[header] = index < fields.Length
                        ? fields[index].Trim()
                        : "";
                }

                table.Rows.Add(row);
            }
        }

        return table;
    }

    private void ShowImportPreview(
        DataTable preview,
        List<DataRow> validRows)
    {
        using var form = new Form
        {
            Text = "Kiểm tra danh sách sản phẩm nhập",
            StartPosition = FormStartPosition.CenterParent,
            Size = new Size(1000, 550),
            MinimumSize = new Size(800, 400),
            BackColor = Color.White
        };

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            RowCount = 3,
            ColumnCount = 1,
            Padding = new Padding(10)
        };

        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));

        var label = new Label
        {
            Dock = DockStyle.Fill,
            Text = $"Tổng: {preview.Rows.Count} dòng | " +
                   $"Hợp lệ: {validRows.Count} dòng | " +
                   $"Lỗi: {preview.Rows.Count - validRows.Count} dòng",
            TextAlign = ContentAlignment.MiddleLeft,
            Font = AppTheme.SubHeading
        };

        var previewGrid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            DataSource = preview
        };

        AppTheme.StyleGrid(previewGrid);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft
        };

        var btnConfirm = new Button
        {
            Text = "Xác nhận nhập",
            Width = 130,
            Height = 35,
            BackColor = AppTheme.Green,
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            Enabled = validRows.Count > 0
        };

        var btnCancel = new Button
        {
            Text = "Hủy",
            Width = 90,
            Height = 35
        };

        btnConfirm.Click += (_, _) =>
        {
            DialogResult confirm = MessageBox.Show(
                $"Bạn muốn nhập {validRows.Count} sản phẩm hợp lệ?",
                "Xác nhận",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes)
                return;

            try
            {
                using var connection = Database.GetConnection();
                connection.Open();

                using var transaction = connection.BeginTransaction();

                try
                {
                    foreach (DataRow row in validRows)
                    {
                        decimal gia;
                        TryImportDecimal(
                            row["GiaBan"].ToString()!, out gia);

                        string tonText =
                            row["TonKhoToiThieu"].ToString()!.Trim();

                        decimal ton = 5m;

                        if (tonText.Length > 0)
                            TryImportDecimal(tonText, out ton);

                        using var command = new SqlCommand(@"
                        INSERT INTO SAN_PHAM
                        (
                            ma_danh_muc, sku, ten_san_pham,
                            don_vi_tinh, gia_ban,
                            ton_kho_toi_thieu, trang_thai
                        )
                        VALUES
                        (
                            @maDanhMuc, @sku, @ten,
                            @donVi, @gia, @ton, 'DangBan'
                        )",
                            connection, transaction);

                        command.Parameters.Add("@maDanhMuc", SqlDbType.Int)
                            .Value = int.Parse(row["MaDanhMuc"].ToString()!);

                        command.Parameters.Add("@sku", SqlDbType.VarChar, 50)
                            .Value = row["SKU"].ToString()!.Trim();

                        command.Parameters.Add("@ten", SqlDbType.NVarChar, 300)
                            .Value = row["TenSanPham"].ToString()!.Trim();

                        command.Parameters.Add("@donVi", SqlDbType.NVarChar, 40)
                            .Value = row["DonVi"].ToString()!.Trim();

                        var giaParameter =
                            command.Parameters.Add("@gia", SqlDbType.Decimal);
                        giaParameter.Precision = 15;
                        giaParameter.Scale = 2;
                        giaParameter.Value = gia;

                        var tonParameter =
                            command.Parameters.Add("@ton", SqlDbType.Decimal);
                        tonParameter.Precision = 18;
                        tonParameter.Scale = 3;
                        tonParameter.Value = ton;

                        command.ExecuteNonQuery();
                    }

                    transaction.Commit();
                }
                catch
                {
                    transaction.Rollback();
                    throw;
                }

                MessageBox.Show(
                    $"Đã nhập thành công {validRows.Count} sản phẩm.",
                    "Hoàn tất",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                form.DialogResult = DialogResult.OK;
                form.Close();

                LoadProducts();
                ClearEditor();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không nhập được dữ liệu.\n" + ex.Message,
                    "Lỗi",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        };

        btnCancel.Click += (_, _) => form.Close();

        buttons.Controls.Add(btnConfirm);
        buttons.Controls.Add(btnCancel);

        layout.Controls.Add(label, 0, 0);
        layout.Controls.Add(previewGrid, 0, 1);
        layout.Controls.Add(buttons, 0, 2);

        form.Controls.Add(layout);
        form.ShowDialog(this);
    }

    private void ClearEditor()
    {
        txtSku.Clear();
        txtTen.Clear();
        txtDonVi.Clear();
        txtGia.Clear();
        txtTonKhoToiThieu.Text = "5";
        if (cboDanhMuc.Items.Count > 0)
            cboDanhMuc.SelectedIndex = 0;

        if (cboTrangThai.Items.Count > 0)
            cboTrangThai.SelectedIndex = 0;

        maSanPhamDangChon = null;
    }

    private void SetEditMode(bool editing)
    {
        txtSku.ReadOnly = !editing;
        txtTen.ReadOnly = !editing;
        txtDonVi.ReadOnly = !editing;
        txtGia.ReadOnly = !editing;
        txtTonKhoToiThieu.ReadOnly = !editing;
        cboDanhMuc.Enabled = coQuyenSua && editing;
        cboTrangThai.Enabled = coQuyenSua && editing;

        // Ẩn hoàn toàn các nút không có quyền.
        btnThem.Visible = coQuyenSua;
        btnSua.Visible = coQuyenSua;
        btnLuu.Visible = coQuyenSua;
        btnHuy.Visible = coQuyenSua;
        btnNgungBan.Visible = coQuyenSua;

        btnThem.Enabled = coQuyenSua && !editing;

        btnSua.Enabled = coQuyenSua &&
                         !editing &&
                         maSanPhamDangChon != null;

        btnLuu.Enabled = coQuyenSua && editing;
        btnHuy.Enabled = coQuyenSua && editing;

        btnNgungBan.Enabled = coQuyenSua &&
                              !editing &&
                              maSanPhamDangChon != null;
    }
}
