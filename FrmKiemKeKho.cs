
using System.Data;
using System.Drawing;
using System.Globalization;
using Microsoft.Data.SqlClient;
using System.Drawing.Printing;

namespace QuanLySieuThi;

public class FrmKiemKeKho : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly DataGridView dgvLots = new();
    private readonly DataGridView dgvHistory = new();
    private readonly DataGridView dgvDetails = new();

    private readonly Label lblSelectedCount = new();
    private readonly Label lblHistoryTitle = new();

    private Button btnCreate = new();
    private Button btnRefresh = new();

    private readonly Button btnPreviewPrint = new();
    private readonly Button btnPrint = new();

    private readonly PrintDocument printDocument = new();
    private readonly PrintPreviewDialog printPreviewDialog = new();

    private DataTable? printDetails;
    private DataRow? printHeader;
    private int printRowIndex;
    private int printPageNumber;

    private readonly TabControl tabs = new();

    public FrmKiemKeKho(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "Kiểm kê kho";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(900, 600);
        Dock = DockStyle.Fill;

        BuildInterface();

        printDocument.BeginPrint += (_, _) =>
        {
            printRowIndex = 0;
            printPageNumber = 0;
        };

        printDocument.PrintPage += PrintDocument_PrintPage;

        printDocument.DefaultPageSettings.PaperSize =
            new PaperSize("A4", 827, 1169);

        printDocument.DefaultPageSettings.Landscape = true;

        printDocument.DefaultPageSettings.Margins =
            new Margins(50, 50, 45, 45);

        printPreviewDialog.Document = printDocument;
        printPreviewDialog.Width = 1000;
        printPreviewDialog.Height = 750;

        Load += (_, _) =>
        {
            LoadLots();
            LoadHistory();
        };
    }

    // =========================
    // GIAO DIỆN CHÍNH
    // =========================

    private void BuildInterface()
    {
        var header = new Panel
        {
            Dock = DockStyle.Top,
            Height = 78,
            BackColor = Color.White,
            Padding = new Padding(20, 12, 20, 8)
        };

        header.Controls.Add(new Label
        {
            Text = "KIỂM KÊ KHO",
            AutoSize = true,
            Font = AppTheme.Heading,
            ForeColor = AppTheme.GreenDark,
            Location = new Point(20, 10)
        });

        header.Controls.Add(new Label
        {
            Text = "Ghi nhận số lượng thực tế và đối chiếu tồn kho theo từng lô hàng",
            AutoSize = true,
            Font = AppTheme.Small,
            ForeColor = AppTheme.Muted,
            Location = new Point(22, 43)
        });

        tabs.Dock = DockStyle.Fill;
        tabs.Font = AppTheme.Body;
        tabs.Padding = new Point(12, 6);

        var tabCreate = new TabPage("Lập phiếu kiểm kê")
        {
            BackColor = AppTheme.Canvas,
            Padding = new Padding(12)
        };

        var tabHistory = new TabPage("Lịch sử kiểm kê")
        {
            BackColor = AppTheme.Canvas,
            Padding = new Padding(12)
        };

        BuildCreateTab(tabCreate);
        BuildHistoryTab(tabHistory);

        tabs.TabPages.Add(tabCreate);
        tabs.TabPages.Add(tabHistory);

        Controls.Add(tabs);
        Controls.Add(header);
    }

    private void BuildCreateTab(TabPage tab)
    {
        var toolbar = new Panel
        {
            Dock = DockStyle.Top,
            Height = 86,
            BackColor = AppTheme.Canvas
        };

        var description = new Label
        {
            Text = "Đánh dấu các lô cần kiểm kê, sau đó nhập số lượng thực tế.",
            AutoSize = true,
            ForeColor = AppTheme.Muted,
            Font = AppTheme.Body,
            Location = new Point(4, 8)
        };

        lblSelectedCount.Text = "Đã chọn: 0 lô";
        lblSelectedCount.AutoSize = true;
        lblSelectedCount.Font = AppTheme.SubHeading;
        lblSelectedCount.ForeColor = AppTheme.GreenDark;
        lblSelectedCount.Location = new Point(4, 42);

        btnRefresh = AppTheme.MakeButton(
            "↻ Làm mới", AppTheme.GreenLight,
            AppTheme.GreenDark, 115);

        btnRefresh.Location = new Point(0, 0);
        btnRefresh.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnRefresh.Click += (_, _) => LoadLots();

        btnCreate = AppTheme.MakeButton(
            "＋ Lập phiếu kiểm kê",
            AppTheme.Green,
            Color.White,
            175);

        btnCreate.Location = new Point(0, 42);
        btnCreate.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnCreate.Click += (_, _) => CreateInventoryCount();

        toolbar.Controls.Add(description);
        toolbar.Controls.Add(lblSelectedCount);
        toolbar.Controls.Add(btnRefresh);
        toolbar.Controls.Add(btnCreate);

        toolbar.Resize += (_, _) =>
        {
            btnRefresh.Left = toolbar.ClientSize.Width - btnRefresh.Width - 5;
            btnCreate.Left = toolbar.ClientSize.Width - btnCreate.Width - 5;
        };

        dgvLots.Dock = DockStyle.Fill;
        dgvLots.AutoGenerateColumns = true;
        dgvLots.AllowUserToAddRows = false;
        dgvLots.AllowUserToDeleteRows = false;
        dgvLots.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;

        AppTheme.StyleGrid(dgvLots);

        dgvLots.CellValueChanged += DgvLots_CellValueChanged;
        dgvLots.CellValidating += DgvLots_CellValidating;
        dgvLots.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (dgvLots.IsCurrentCellDirty)
                dgvLots.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };

        dgvLots.DataError += (_, e) =>
        {
            e.ThrowException = false;
            MessageBox.Show(
                "Giá trị nhập không hợp lệ.",
                "Kiểm tra dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        };

        tab.Controls.Add(dgvLots);
        tab.Controls.Add(toolbar);

        ConfigureLotGrid();
    }

    private void ConfigureLotGrid()
    {
        dgvLots.AutoGenerateColumns = true;

        dgvLots.DataBindingComplete += (_, _) =>
        {
            if (dgvLots.Columns.Count == 0)
                return;

            SetColumn("chon", "Chọn", 7, false);
            SetColumn("ma_lo_hang", "Mã lô", 7, true);
            SetColumn("sku", "SKU", 11, true);
            SetColumn("ten_san_pham", "Tên sản phẩm", 20, true);
            SetColumn("ma_lo_ncc", "Mã lô NCC", 13, true);
            SetColumn("han_su_dung", "Hạn sử dụng", 12, true);
            SetColumn("so_luong_he_thong", "Tồn hệ thống", 11, true);
            SetColumn("so_luong_thuc_te", "Thực tế", 10, false);
            SetColumn("chenh_lech", "Chênh lệch", 10, true);
            SetColumn("ghi_chu", "Ghi chú", 19, false);

            if (dgvLots.Columns.Contains("so_luong_he_thong"))
                dgvLots.Columns["so_luong_he_thong"]!
                    .DefaultCellStyle.Format = "N3";

            if (dgvLots.Columns.Contains("so_luong_thuc_te"))
                dgvLots.Columns["so_luong_thuc_te"]!
                    .DefaultCellStyle.Format = "N3";

            if (dgvLots.Columns.Contains("chenh_lech"))
                dgvLots.Columns["chenh_lech"]!
                    .DefaultCellStyle.Format = "+#,##0.000;-#,##0.000;0.000";

            if (dgvLots.Columns.Contains("han_su_dung"))
                dgvLots.Columns["han_su_dung"]!
                    .DefaultCellStyle.Format = "dd/MM/yyyy";
        };
    }

    private void SetColumn(
        string name,
        string title,
        float fill,
        bool readOnly)
    {
        if (!dgvLots.Columns.Contains(name))
            return;

        var column = dgvLots.Columns[name]!;

        column.HeaderText = title;
        column.FillWeight = fill;
        column.ReadOnly = readOnly;
        column.SortMode = DataGridViewColumnSortMode.Automatic;
    }

    // =========================
    // TẢI DANH SÁCH LÔ HÀNG
    // =========================

    private void LoadLots()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
                SELECT
                    CAST(0 AS BIT) AS chon,
                    lh.ma_lo_hang,
                    sp.sku,
                    sp.ten_san_pham,
                    lh.ma_lo_ncc,
                    lh.han_su_dung,
                    lh.so_luong_con_lai AS so_luong_he_thong,
                    CAST(NULL AS DECIMAL(18,3)) AS so_luong_thuc_te,
                    CAST(0 AS DECIMAL(18,3)) AS chenh_lech,
                    CAST(NULL AS NVARCHAR(255)) AS ghi_chu
                FROM LO_HANG lh
                INNER JOIN SAN_PHAM sp
                    ON lh.ma_san_pham = sp.ma_san_pham
                ORDER BY
                    sp.ten_san_pham,
                    lh.han_su_dung,
                    lh.ma_lo_hang;";

            using var adapter = new SqlDataAdapter(sql, connection);

            var table = new DataTable();
            adapter.Fill(table);

            dgvLots.DataSource = table;

            UpdateSelectedCount();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách lô hàng:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =========================
    // TÍNH CHÊNH LỆCH
    // =========================

    private void DgvLots_CellValueChanged(
        object? sender,
        DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 0)
            return;

        string columnName =
            dgvLots.Columns[e.ColumnIndex].Name;

        if (columnName == "so_luong_thuc_te")
        {
            var row = dgvLots.Rows[e.RowIndex];

            if (decimal.TryParse(
                Convert.ToString(row.Cells["so_luong_thuc_te"].Value),
                NumberStyles.Number,
                CultureInfo.CurrentCulture,
                out decimal actual))
            {
                decimal system = Convert.ToDecimal(
                    row.Cells["so_luong_he_thong"].Value);

                row.Cells["chenh_lech"].Value = actual - system;
            }
        }

        if (columnName == "chon")
            UpdateSelectedCount();
    }

    private void DgvLots_CellValidating(
    object? sender,
    DataGridViewCellValidatingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 0)
            return;

        if (dgvLots.Columns[e.ColumnIndex].Name != "so_luong_thuc_te")
            return;

        string value = Convert.ToString(e.FormattedValue)?.Trim() ?? "";

        // Cho phép để trống nếu chưa nhập số lượng thực tế
        if (string.IsNullOrWhiteSpace(value))
            return;

        // Nếu đã nhập thì phải là số hợp lệ và không âm
        if (!decimal.TryParse(
                value,
                NumberStyles.Number,
                CultureInfo.CurrentCulture,
                out decimal quantity)
            || quantity < 0)
        {
            e.Cancel = true;

            MessageBox.Show(
                "Số lượng thực tế phải là số hợp lệ và không được âm.",
                "Dữ liệu không hợp lệ",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    private void UpdateSelectedCount()
    {
        int count = 0;

        foreach (DataGridViewRow row in dgvLots.Rows)
        {
            if (Convert.ToBoolean(row.Cells["chon"].Value ?? false))
                count++;
        }

        lblSelectedCount.Text = $"Đã chọn: {count} lô";
    }

    // =========================
    // LẬP PHIẾU KIỂM KÊ
    // =========================

    private void CreateInventoryCount()
    {
        try
        {
            dgvLots.EndEdit();

            if (dgvLots.DataSource is not DataTable source)
                return;

            var tvp = new DataTable();

            // Phải đúng thứ tự và kiểu dữ liệu của TVP_ChiTietKiemKe
            tvp.Columns.Add("ma_lo_hang", typeof(int));
            tvp.Columns.Add("so_luong_thuc_te", typeof(decimal));
            tvp.Columns.Add("ghi_chu", typeof(string));

            foreach (DataRow row in source.Rows)
            {
                if (!Convert.ToBoolean(row["chon"]))
                    continue;

                if (row.IsNull("so_luong_thuc_te"))
                {
                    throw new Exception(
                        $"Bạn chưa nhập số lượng thực tế cho lô hàng {row["ma_lo_hang"]}.");
                }

                decimal actual = Convert.ToDecimal(
                    row["so_luong_thuc_te"]);

                if (actual < 0)
                    throw new Exception("Số lượng thực tế không được âm.");

                tvp.Rows.Add(
                    Convert.ToInt32(row["ma_lo_hang"]),
                    actual,
                    row.IsNull("ghi_chu")
                        ? DBNull.Value
                        : row["ghi_chu"]);
            }

            if (tvp.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Bạn chưa chọn lô hàng nào để kiểm kê.",
                    "Chưa có dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return;
            }

            var confirm = MessageBox.Show(
                $"Bạn đang lập phiếu kiểm kê với {tvp.Rows.Count} lô hàng.\n\nTiếp tục?",
                "Xác nhận lập phiếu",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes)
                return;

            string ghiChu = "";

            using var connection = Database.GetConnection();
            connection.Open();

            using var command = new SqlCommand(
                "dbo.sp_LapPhieuKiemKe",
                connection);

            command.CommandType = CommandType.StoredProcedure;

            command.Parameters.Add(
                "@ma_nhan_vien",
                SqlDbType.Int).Value = currentUser.MaNhanVien;

            command.Parameters.Add(
                "@ghi_chu",
                SqlDbType.NVarChar,
                255).Value = ghiChu;

            var parameter = command.Parameters.Add(
                "@ChiTiet",
                SqlDbType.Structured);

            parameter.TypeName = "dbo.TVP_ChiTietKiemKe";
            parameter.Value = tvp;

            using var reader = command.ExecuteReader();

            if (reader.Read())
            {
                int id = Convert.ToInt32(
                    reader["ma_phieu_kiem_ke"]);

                string status = Convert.ToString(
                    reader["trang_thai"]) ?? "";

                string message = Convert.ToString(
                    reader["thong_bao"]) ?? "";

                MessageBox.Show(
                    $"Mã phiếu kiểm kê: {id}\n" +
                    $"Trạng thái: {status}\n\n{message}",
                    "Thành công",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }

            LoadLots();
            LoadHistory();

            tabs.SelectedIndex = 1;
        }
        catch (SqlException ex)
        {
            MessageBox.Show(
                "SQL Server từ chối lập phiếu kiểm kê:\n" + ex.Message,
                "Lỗi nghiệp vụ",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể lập phiếu kiểm kê:\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =========================
    // LỊCH SỬ KIỂM KÊ
    // =========================


    private void BuildHistoryTab(TabPage tab)
    {
        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 210,
            BackColor = AppTheme.Canvas,
            BorderStyle = BorderStyle.None
        };

        var topPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas
        };

        lblHistoryTitle.Text = "DANH SÁCH PHIẾU KIỂM KÊ";
        lblHistoryTitle.Dock = DockStyle.Top;
        lblHistoryTitle.Height = 32;
        lblHistoryTitle.Font = AppTheme.SubHeading;
        lblHistoryTitle.ForeColor = AppTheme.GreenDark;

        var printToolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 42,
            FlowDirection = FlowDirection.LeftToRight,
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0, 4, 0, 4)
        };

        btnPreviewPrint.Text = "Xem trước khi in";
        btnPreviewPrint.Width = 145;
        btnPreviewPrint.Height = 32;
        btnPreviewPrint.Click += (_, _) => PreviewInventoryCount();

        btnPrint.Text = "In phiếu";
        btnPrint.Width = 100;
        btnPrint.Height = 32;
        btnPrint.Click += (_, _) => PrintInventoryCount();

        printToolbar.Controls.Add(btnPreviewPrint);
        printToolbar.Controls.Add(btnPrint);

        dgvHistory.Dock = DockStyle.Fill;
        dgvHistory.ReadOnly = true;
        dgvHistory.AutoGenerateColumns = true;

        AppTheme.StyleGrid(dgvHistory);

        dgvHistory.SelectionChanged += (_, _) =>
        {
            if (dgvHistory.CurrentRow?.Cells["ma_phieu_kiem_ke"].Value
                is object value)
            {
                LoadDetails(Convert.ToInt32(value));
            }
        };

        topPanel.Controls.Add(dgvHistory);
        topPanel.Controls.Add(printToolbar);
        topPanel.Controls.Add(lblHistoryTitle);

        var bottomPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas
        };

        var detailTitle = new Label
        {
            Text = "CHI TIẾT KIỂM KÊ",
            Dock = DockStyle.Top,
            Height = 32,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark
        };

        dgvDetails.Dock = DockStyle.Fill;
        dgvDetails.ReadOnly = true;
        dgvDetails.AutoGenerateColumns = true;

        AppTheme.StyleGrid(dgvDetails);

        bottomPanel.Controls.Add(dgvDetails);
        bottomPanel.Controls.Add(detailTitle);

        split.Panel1.Controls.Add(topPanel);
        split.Panel2.Controls.Add(bottomPanel);

        tab.Controls.Add(split);

        ConfigureHistoryGrid();
        ConfigureDetailsGrid();
    }


    private void ConfigureHistoryGrid()
    {
        dgvHistory.DataBindingComplete += (_, _) =>
        {
            SetHistoryColumn("ma_phieu_kiem_ke", "Mã phiếu", 12);
            SetHistoryColumn("ngay_kiem_ke", "Ngày kiểm kê", 20);
            SetHistoryColumn("ho_ten", "Nhân viên lập", 25);
            SetHistoryColumn("trang_thai", "Trạng thái", 17);

           
            SetHistoryColumn("ghi_chu", "Ghi chú", 26);

            if (dgvHistory.Columns.Contains("ngay_kiem_ke"))
                dgvHistory.Columns["ngay_kiem_ke"]!
                    .DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";
        };
        dgvHistory.CellFormatting += (_, e) =>
        {
            if (e.RowIndex < 0 ||
     e.ColumnIndex < 0 ||
     dgvHistory.Columns[e.ColumnIndex].Name != "trang_thai")
                return;

            string status = Convert.ToString(e.Value) ?? "";

            if (status == "ChoDuyet")
            {
                e.Value = "Chờ duyệt";
                e.CellStyle.ForeColor = Color.DarkOrange;
            }
            else if (status == "DaDuyet")
            {
                e.Value = "Đã duyệt";
                e.CellStyle.ForeColor = AppTheme.Green;
            }
            else if (status == "DaHuy")
            {
                e.Value = "Đã hủy";
                e.CellStyle.ForeColor = AppTheme.Red;
            }

            e.CellStyle.Font = new Font(AppTheme.Body, FontStyle.Bold);
            e.FormattingApplied = true;
        };
    }

    private void SetHistoryColumn(
        string name,
        string title,
        float fill)
    {
        if (!dgvHistory.Columns.Contains(name))
            return;

        dgvHistory.Columns[name]!.HeaderText = title;
        dgvHistory.Columns[name]!.FillWeight = fill;
    }

    private void ConfigureDetailsGrid()
    {
        dgvDetails.DataBindingComplete += (_, _) =>
        {
            SetDetailColumn("ma_lo_hang", "Mã lô", 10);
            SetDetailColumn("ma_lo_ncc", "Mã lô NCC", 15);
            SetDetailColumn("sku", "SKU", 12);
            SetDetailColumn("ten_san_pham", "Tên sản phẩm", 22);
            SetDetailColumn("so_luong_he_thong", "Tồn hệ thống", 13);
            SetDetailColumn("so_luong_thuc_te", "Thực tế", 12);
            SetDetailColumn("chenh_lech", "Chênh lệch", 12);
            SetDetailColumn("ghi_chu", "Ghi chú", 20);

            foreach (string name in new[]
            {
    "so_luong_he_thong",
    "so_luong_thuc_te"
})
            {
                if (dgvDetails.Columns.Contains(name))
                    dgvDetails.Columns[name]!
                        .DefaultCellStyle.Format = "N3";
            }

            if (dgvDetails.Columns.Contains("chenh_lech"))
            {
                dgvDetails.Columns["chenh_lech"]!
                    .DefaultCellStyle.Format = "+#,##0.000;-#,##0.000;0.000";
            }
           
        };
    }

    private void SetDetailColumn(
        string name,
        string title,
        float fill)
    {
        if (!dgvDetails.Columns.Contains(name))
            return;

        dgvDetails.Columns[name]!.HeaderText = title;
        dgvDetails.Columns[name]!.FillWeight = fill;
    }

    private void LoadHistory()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
                SELECT
                    pk.ma_phieu_kiem_ke,
                    pk.ngay_kiem_ke,
                    nv.ho_ten,
                    pk.trang_thai,
                    pk.ghi_chu
                FROM PHIEU_KIEM_KE pk
                INNER JOIN NHAN_VIEN nv
                    ON pk.ma_nhan_vien = nv.ma_nhan_vien
                ORDER BY pk.ma_phieu_kiem_ke DESC;";

            using var adapter = new SqlDataAdapter(sql, connection);

            var table = new DataTable();
            adapter.Fill(table);

            dgvHistory.DataSource = table;

            if (table.Rows.Count == 0)
                dgvDetails.DataSource = null;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải lịch sử kiểm kê:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void LoadDetails(int maPhieu)
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
                SELECT
                    lh.ma_lo_hang,
                    lh.ma_lo_ncc,
                    sp.sku,
                    sp.ten_san_pham,
                    ct.so_luong_he_thong,
                    ct.so_luong_thuc_te,
                    ct.chenh_lech,
                    ct.ghi_chu
                FROM CHI_TIET_KIEM_KE ct
                INNER JOIN LO_HANG lh
                    ON ct.ma_lo_hang = lh.ma_lo_hang
                INNER JOIN SAN_PHAM sp
                    ON lh.ma_san_pham = sp.ma_san_pham
                WHERE ct.ma_phieu_kiem_ke = @ma_phieu_kiem_ke
                ORDER BY lh.ma_lo_hang;";

            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add(
                "@ma_phieu_kiem_ke",
                SqlDbType.Int).Value = maPhieu;

            using var adapter = new SqlDataAdapter(command);

            var table = new DataTable();
            adapter.Fill(table);

            dgvDetails.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải chi tiết kiểm kê:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
    private bool LoadPrintData()
    {
        if (dgvHistory.CurrentRow == null ||
            dgvHistory.CurrentRow.Cells["ma_phieu_kiem_ke"].Value == null)
        {
            MessageBox.Show(
                "Vui lòng chọn phiếu kiểm kê cần in.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            return false;
        }

        int maPhieu = Convert.ToInt32(
            dgvHistory.CurrentRow.Cells["ma_phieu_kiem_ke"].Value);

        using SqlConnection conn = Database.GetConnection();
        conn.Open();

        string sqlHeader = @"
        SELECT
            pk.ma_phieu_kiem_ke,
            pk.ngay_kiem_ke,
            nv.ho_ten,
            pk.ghi_chu
        FROM PHIEU_KIEM_KE pk
        INNER JOIN NHAN_VIEN nv
            ON pk.ma_nhan_vien = nv.ma_nhan_vien
        WHERE pk.ma_phieu_kiem_ke = @ma_phieu_kiem_ke;";

        using SqlCommand cmdHeader = new(sqlHeader, conn);
        cmdHeader.Parameters.AddWithValue("@ma_phieu_kiem_ke", maPhieu);

        DataTable headerTable = new();

        using (SqlDataAdapter adapter = new(cmdHeader))
        {
            adapter.Fill(headerTable);
        }

        if (headerTable.Rows.Count == 0)
            return false;

        printHeader = headerTable.Rows[0];

        string sqlDetails = @"
        SELECT
            lh.ma_lo_hang,
            lh.ma_lo_ncc,
            sp.sku,
            sp.ten_san_pham,
            ct.so_luong_he_thong,
            ct.so_luong_thuc_te,
            ct.chenh_lech,
            ct.ghi_chu
        FROM CHI_TIET_KIEM_KE ct
        INNER JOIN LO_HANG lh
            ON ct.ma_lo_hang = lh.ma_lo_hang
        INNER JOIN SAN_PHAM sp
            ON lh.ma_san_pham = sp.ma_san_pham
        WHERE ct.ma_phieu_kiem_ke = @ma_phieu_kiem_ke
        ORDER BY lh.ma_lo_hang;";

        using SqlCommand cmdDetails = new(sqlDetails, conn);
        cmdDetails.Parameters.AddWithValue("@ma_phieu_kiem_ke", maPhieu);

        printDetails = new DataTable();

        using (SqlDataAdapter adapter = new(cmdDetails))
        {
            adapter.Fill(printDetails);
        }

        return printDetails.Rows.Count > 0;
    }
    private void PreviewInventoryCount()
    {
        if (!LoadPrintData())
            return;

        printPreviewDialog.Document = printDocument;
        printPreviewDialog.ShowDialog(this);
    }

    private void PrintInventoryCount()
    {
        if (!LoadPrintData())
            return;

        using PrintDialog dialog = new()
        {
            Document = printDocument,
            UseEXDialog = true
        };

        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            printDocument.Print();
        }
    }


    private void PrintDocument_PrintPage(
        object sender,
        PrintPageEventArgs e)
    {
        if (printHeader == null || printDetails == null)
            return;

        Graphics g = e.Graphics!;
        Rectangle bounds = e.MarginBounds;

        Color greenDark = Color.FromArgb(17, 78, 39);
        Color green = Color.FromArgb(23, 107, 53);
        Color greenLight = Color.FromArgb(232, 243, 235);
        Color borderColor = Color.FromArgb(190, 200, 190);

        using Font brandFont = new("Arial", 12, FontStyle.Bold);
        using Font titleFont = new("Arial", 20, FontStyle.Bold);
        using Font headingFont = new("Arial", 10, FontStyle.Bold);
        using Font normalFont = new("Arial", 10);
        using Font smallFont = new("Arial", 8.5f);

        using Brush blackBrush = new SolidBrush(Color.Black);
        using Brush greenBrush = new SolidBrush(greenDark);
        using Brush whiteBrush = new SolidBrush(Color.White);
        using Brush lightBrush = new SolidBrush(greenLight);

        using Pen borderPen = new(borderColor, 1);
        using Pen greenPen = new(green, 1.5f);

        using StringFormat center = new()
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center
        };

        using StringFormat left = new()
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Center,
            Trimming = StringTrimming.EllipsisCharacter
        };

        using StringFormat right = new()
        {
            Alignment = StringAlignment.Far,
            LineAlignment = StringAlignment.Center
        };

        int x = bounds.Left;
        int y = bounds.Top;
        int width = bounds.Width;


        // =========================
        // PHẦN ĐẦU PHIẾU
        // =========================

        string maPhieu =
            Convert.ToString(printHeader["ma_phieu_kiem_ke"]) ?? "";

        string ngayKiemKe = Convert.ToDateTime(
            printHeader["ngay_kiem_ke"])
            .ToString("dd/MM/yyyy HH:mm");

        string nguoiLap =
            Convert.ToString(printHeader["ho_ten"]) ?? "";

        string ghiChu = printHeader["ghi_chu"] == DBNull.Value
            ? ""
            : Convert.ToString(printHeader["ghi_chu"]) ?? "";

        g.DrawString(
            "HƯNG LONG MINI MART",
            brandFont,
            greenBrush,
            new Rectangle(x, y, width, 25),
            center);

        y += 32;

        g.DrawString(
            "PHIẾU KIỂM KÊ KHO",
            titleFont,
            blackBrush,
            new Rectangle(x, y, width, 38),
            center);

        y += 43;

        // Ngày kiểm kê ngay dưới tiêu đề
        g.DrawString(
            $"Ngày kiểm kê: {ngayKiemKe}",
            normalFont,
            blackBrush,
            new Rectangle(x, y, width, 25),
            center);

        y += 30;

        g.DrawLine(greenPen, x, y, x + width, y);
        y += 18;

        // =========================
        // THÔNG TIN PHIẾU
        // =========================

        int infoHeight = 30;

        // Hàng 1: Mã phiếu
        g.FillRectangle(lightBrush, x, y, width, infoHeight);
        g.DrawRectangle(borderPen, x, y, width, infoHeight);

        g.DrawString(
            $"Mã phiếu: {maPhieu}",
            normalFont,
            blackBrush,
            new Rectangle(x + 10, y, width - 20, infoHeight),
            left);

        y += infoHeight;

        // Hàng 2: Người lập và ghi chú
        g.DrawRectangle(borderPen, x, y, width, infoHeight);

        int halfWidth = width / 2;

        g.DrawLine(
            borderPen,
            x + halfWidth, y,
            x + halfWidth, y + infoHeight);

        g.DrawString(
            $"Người lập phiếu: {nguoiLap}",
            normalFont,
            blackBrush,
            new Rectangle(x + 10, y, halfWidth - 15, infoHeight),
            left);

        g.DrawString(
            $"Ghi chú: {ghiChu}",
            normalFont,
            blackBrush,
            new Rectangle(x + halfWidth + 10, y, halfWidth - 15, infoHeight),
            left);

        y += 42;

        // =========================
        // BẢNG CHI TIẾT
        // =========================

        string[] headers =
        {
        "Mã lô",
        "Mã lô NCC",
        "SKU",
        "Tên sản phẩm",
        "SL hệ thống",
        "SL thực tế",
        "Chênh lệch",
        "Ghi chú"
    };

        int[] columnWidths =
        {
        55, 85, 85, 190, 100, 100, 100, 0
    };

        int fixedWidth = columnWidths.Sum();
        columnWidths[7] = Math.Max(70, width - fixedWidth);

        int headerHeight = 38;
        int rowHeight = 34;

        int currentX = x;

        using Brush headerBrush = new SolidBrush(greenDark);

        for (int i = 0; i < headers.Length; i++)
        {
            Rectangle cell = new(
                currentX, y, columnWidths[i], headerHeight);

            g.FillRectangle(headerBrush, cell);
            g.DrawRectangle(Pens.White, cell);

            g.DrawString(
                headers[i],
                smallFont,
                whiteBrush,
                cell,
                center);

            currentX += columnWidths[i];
        }

        y += headerHeight;

        // =========================
        // DỮ LIỆU CHI TIẾT
        // =========================

        int reservedHeight = 125;
        int bottomLimit = bounds.Bottom - reservedHeight;

        while (printRowIndex < printDetails.Rows.Count)
        {
            if (y + rowHeight > bottomLimit)
            {
                e.HasMorePages = true;
                return;
            }

            DataRow row = printDetails.Rows[printRowIndex];

            string[] values =
            {
            Convert.ToString(row["ma_lo_hang"]) ?? "",
            Convert.ToString(row["ma_lo_ncc"]) ?? "",
            Convert.ToString(row["sku"]) ?? "",
            Convert.ToString(row["ten_san_pham"]) ?? "",
            Convert.ToDecimal(row["so_luong_he_thong"]).ToString("N3"),
            Convert.ToDecimal(row["so_luong_thuc_te"]).ToString("N3"),
            Convert.ToDecimal(row["chenh_lech"])
                .ToString("+#,##0.000;-#,##0.000;0.000"),
            row["ghi_chu"] == DBNull.Value
                ? ""
                : Convert.ToString(row["ghi_chu"]) ?? ""
        };

            currentX = x;

            for (int i = 0; i < values.Length; i++)
            {
                Rectangle cell = new(
                    currentX, y, columnWidths[i], rowHeight);

                if (printRowIndex % 2 == 1)
                    g.FillRectangle(lightBrush, cell);

                g.DrawRectangle(borderPen, cell);

                StringFormat format = i == 3 || i == 7
                    ? left
                    : center;

                g.DrawString(
                    values[i],
                    smallFont,
                    blackBrush,
                    new Rectangle(
                        cell.X + 4,
                        cell.Y + 2,
                        cell.Width - 8,
                        cell.Height - 4),
                    format);

                currentX += columnWidths[i];
            }

            y += rowHeight;
            printRowIndex++;
        }

        // =========================
        // TỔNG HỢP
        // =========================

        decimal tongChenhLech = printDetails.AsEnumerable()
            .Sum(r => Math.Abs(
                Convert.ToDecimal(r["chenh_lech"])));

        y += 16;

        g.DrawLine(greenPen, x, y, x + width, y);
        y += 10;

        g.DrawString(
            $"Tổng số lô kiểm kê: {printDetails.Rows.Count}",
            headingFont,
            greenBrush,
            x,
            y);

        g.DrawString(
            $"Tổng chênh lệch tuyệt đối: {tongChenhLech:N3}",
            headingFont,
            greenBrush,
            new Rectangle(x + 300, y, width - 300, 25),
            right);

        // =========================
        // KÝ XÁC NHẬN
        // =========================

        y += 45;

        g.DrawString(
            "NGƯỜI LẬP PHIẾU",
            headingFont,
            blackBrush,
            new Rectangle(x, y, 220, 22),
            center);

        g.DrawString(
            "QUẢN LÝ SIÊU THỊ",
            headingFont,
            blackBrush,
            new Rectangle(x + width - 220, y, 220, 22),
            center);

        y += 22;

        g.DrawString(
            "(Ký, ghi rõ họ tên)",
            smallFont,
            blackBrush,
            new Rectangle(x, y, 220, 20),
            center);

        g.DrawString(
            "(Ký, ghi rõ họ tên)",
            smallFont,
            blackBrush,
            new Rectangle(x + width - 220, y, 220, 20),
            center);

        e.HasMorePages = false;
    }

}
