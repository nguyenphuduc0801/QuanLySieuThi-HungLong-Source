
using System.Data;
using System.Drawing;
using Microsoft.Data.SqlClient;
using System.Drawing.Printing;

namespace QuanLySieuThi;

public class FrmDieuChinhKho : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly DataGridView dgvCounts = new();
    private readonly DataGridView dgvCountDetails = new();
    private readonly DataGridView dgvAdjustments = new();
    private readonly DataGridView dgvAdjustmentDetails = new();

    private Button btnRefreshCounts = new();
    private Button btnCreate = new();
    private Button btnRefreshAdjustments = new();
    private Button btnApprove = new();
    private Button btnPrint = new();
    private readonly TextBox txtReason = new();

    private readonly Label lblCountInfo = new();
    private readonly Label lblAdjustmentInfo = new();

    private readonly TabControl tabs = new();

    public FrmDieuChinhKho(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "Điều chỉnh kho";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(950, 650);
        Dock = DockStyle.Fill;

        BuildInterface();

        Load += (_, _) =>
        {
            LoadPendingCounts();
            LoadAdjustments();
        };
    }

    // ==========================================
    // GIAO DIỆN
    // ==========================================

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
            Text = "ĐIỀU CHỈNH KHO",
            AutoSize = true,
            Font = AppTheme.Heading,
            ForeColor = AppTheme.GreenDark,
            Location = new Point(20, 10)
        });

        header.Controls.Add(new Label
        {
            Text = "Lập và phê duyệt phiếu điều chỉnh tồn kho theo kết quả kiểm kê",
            AutoSize = true,
            Font = AppTheme.Small,
            ForeColor = AppTheme.Muted,
            Location = new Point(22, 43)
        });

        tabs.Dock = DockStyle.Fill;
        tabs.Font = AppTheme.Body;

        var tabCreate = new TabPage("Lập phiếu điều chỉnh")
        {
            BackColor = AppTheme.Canvas,
            Padding = new Padding(12)
        };

        var tabHistory = new TabPage("Danh sách phiếu điều chỉnh")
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
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = AppTheme.Canvas,
            Padding = Padding.Empty,
            Margin = Padding.Empty
        };

        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 88));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 45));

        var toolbar = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas
        };

        toolbar.Controls.Add(new Label
        {
            Text = "Chọn phiếu kiểm kê đã lập để tạo phiếu điều chỉnh.",
            AutoSize = true,
            Location = new Point(4, 5),
            ForeColor = AppTheme.Muted
        });

        lblCountInfo.Text = "Chưa chọn phiếu kiểm kê";
        lblCountInfo.AutoSize = true;
        lblCountInfo.Location = new Point(4, 32);
        lblCountInfo.Font = AppTheme.SubHeading;
        lblCountInfo.ForeColor = AppTheme.GreenDark;

        btnRefreshCounts = AppTheme.MakeButton(
            "↻ Làm mới",
            AppTheme.GreenLight,
            AppTheme.GreenDark,
            110);

        btnRefreshCounts.Location = new Point(0, 5);
        btnRefreshCounts.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnRefreshCounts.Click += (_, _) => LoadPendingCounts();

        toolbar.Resize += (_, _) =>
        {
            btnRefreshCounts.Left =
                toolbar.ClientSize.Width - btnRefreshCounts.Width - 5;
        };

        toolbar.Controls.Add(lblCountInfo);
        toolbar.Controls.Add(btnRefreshCounts);

        dgvCounts.Dock = DockStyle.Fill;
        dgvCounts.ReadOnly = true;
        dgvCounts.AutoGenerateColumns = true;
        dgvCounts.AllowUserToAddRows = false;
        AppTheme.StyleGrid(dgvCounts);

        dgvCounts.SelectionChanged += (_, _) =>
        {
            if (dgvCounts.CurrentRow?.Cells["ma_phieu_kiem_ke"].Value
                is object value)
            {
                int id = Convert.ToInt32(value);
                LoadCountDetails(id);

                lblCountInfo.Text = $"Đang chọn phiếu kiểm kê #{id}";
            }
            else
            {
                dgvCountDetails.DataSource = null;
                lblCountInfo.Text = "Chưa chọn phiếu kiểm kê";
            }
        };

        ConfigureCountGrid();

        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = AppTheme.Canvas,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };

        bottom.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        bottom.RowStyles.Add(new RowStyle(SizeType.Absolute, 82));

        dgvCountDetails.Dock = DockStyle.Fill;
        dgvCountDetails.ReadOnly = true;
        dgvCountDetails.AutoGenerateColumns = true;
        AppTheme.StyleGrid(dgvCountDetails);

        ConfigureCountDetailGrid();

        var actionPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Padding = new Padding(10)
        };

        var lblReason = new Label
        {
            Text = "Lý do điều chỉnh:",
            AutoSize = true,
            Location = new Point(10, 13),
            ForeColor = AppTheme.Ink
        };

        txtReason.Location = new Point(125, 9);
        txtReason.Width = 360;
        txtReason.Height = 30;
        txtReason.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
        txtReason.Text = "Điều chỉnh theo kết quả kiểm kê";
        txtReason.MaxLength = 255;

        btnCreate = AppTheme.MakeButton(
            "＋ Lập phiếu điều chỉnh",
            AppTheme.Green,
            Color.White,
            190);

        btnCreate.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnCreate.Location = new Point(0, 7);
        btnCreate.Click += (_, _) => CreateAdjustment();

        actionPanel.Resize += (_, _) =>
        {
            btnCreate.Left =
                actionPanel.ClientSize.Width - btnCreate.Width - 10;

            txtReason.Width = Math.Max(
                150,
                btnCreate.Left - txtReason.Left - 15);
        };

        actionPanel.Controls.Add(lblReason);
        actionPanel.Controls.Add(txtReason);
        actionPanel.Controls.Add(btnCreate);

        bottom.Controls.Add(dgvCountDetails, 0, 0);
        bottom.Controls.Add(actionPanel, 0, 1);

        layout.Controls.Add(toolbar, 0, 0);
        layout.Controls.Add(dgvCounts, 0, 1);
        layout.Controls.Add(bottom, 0, 2);

        tab.Controls.Add(layout);
    }

    private void BuildHistoryTab(TabPage tab)
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = AppTheme.Canvas,
            Padding = Padding.Empty,
            Margin = Padding.Empty
        };

        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 60));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 52));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 48));

        var toolbar = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas
        };

        lblAdjustmentInfo.Text = "Danh sách phiếu điều chỉnh";
        lblAdjustmentInfo.AutoSize = true;
        lblAdjustmentInfo.Font = AppTheme.SubHeading;
        lblAdjustmentInfo.ForeColor = AppTheme.GreenDark;
        lblAdjustmentInfo.Location = new Point(4, 12);

        btnRefreshAdjustments = AppTheme.MakeButton(
            "↻ Làm mới",
            AppTheme.GreenLight,
            AppTheme.GreenDark,
            110);

        btnRefreshAdjustments.Anchor =
            AnchorStyles.Top | AnchorStyles.Right;

        btnApprove = AppTheme.MakeButton(
            "✓ Duyệt phiếu",
            AppTheme.Green,
            Color.White,
            135);
        btnPrint = AppTheme.MakeButton(
    "In / Xuất PDF",
    AppTheme.GreenLight,
    AppTheme.GreenDark,
    130);

        btnPrint.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnPrint.Enabled = false;
        btnPrint.Click += (_, _) => PrintAdjustment();
        // Nhân viên kho không có quyền duyệt phiếu.
        btnApprove.Visible = currentUser.TenVaiTro == "QuanTriVien";

        btnApprove.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnApprove.Click += (_, _) => ApproveAdjustment();

        btnRefreshAdjustments.Click += (_, _) => LoadAdjustments();

        toolbar.Resize += (_, _) =>
        {
            btnPrint.Left =
                toolbar.ClientSize.Width - btnPrint.Width - 5;

            btnApprove.Left =
                btnPrint.Left - btnApprove.Width - 8;

            btnRefreshAdjustments.Left =
                btnApprove.Left - btnRefreshAdjustments.Width - 8;
        };
        toolbar.Controls.Add(lblAdjustmentInfo);
        toolbar.Controls.Add(btnRefreshAdjustments);
        toolbar.Controls.Add(btnApprove);
        toolbar.Controls.Add(btnPrint);

        dgvAdjustments.Dock = DockStyle.Fill;
        dgvAdjustments.ReadOnly = true;
        dgvAdjustments.AutoGenerateColumns = true;
        AppTheme.StyleGrid(dgvAdjustments);

        dgvAdjustments.SelectionChanged += (_, _) =>
        {
            if (dgvAdjustments.CurrentRow?.Cells["ma_dieu_chinh"].Value
                is object value)
            {
                int id = Convert.ToInt32(value);
                LoadAdjustmentDetails(id);
                UpdateApproveButton();
                UpdatePrintButton();
            }
            else
            {
                dgvAdjustmentDetails.DataSource = null;
                btnApprove.Enabled = false;
                btnPrint.Enabled = false;
            }
        };

        ConfigureAdjustmentGrid();

        dgvAdjustmentDetails.Dock = DockStyle.Fill;
        dgvAdjustmentDetails.ReadOnly = true;
        dgvAdjustmentDetails.AutoGenerateColumns = true;
        AppTheme.StyleGrid(dgvAdjustmentDetails);

        ConfigureAdjustmentDetailGrid();

        layout.Controls.Add(toolbar, 0, 0);
        layout.Controls.Add(dgvAdjustments, 0, 1);
        layout.Controls.Add(dgvAdjustmentDetails, 0, 2);

        tab.Controls.Add(layout);
    }

    // ==========================================
    // CẤU HÌNH CỘT
    // ==========================================

    private void ConfigureCountGrid()
    {
        dgvCounts.DataBindingComplete += (_, _) =>
        {
            SetGridColumn(dgvCounts, "ma_phieu_kiem_ke", "Mã phiếu", 10);
            SetGridColumn(dgvCounts, "ngay_kiem_ke", "Ngày kiểm kê", 18);
            SetGridColumn(dgvCounts, "ho_ten", "Nhân viên lập", 22);
            SetGridColumn(dgvCounts, "trang_thai", "Trạng thái", 15);
            SetGridColumn(dgvCounts, "so_lo_kiem_ke", "Số lô", 10);
            SetGridColumn(dgvCounts, "so_lo_chenh_lech", "Số lô chênh lệch", 15);
            SetGridColumn(dgvCounts, "ghi_chu", "Ghi chú", 25);

            if (dgvCounts.Columns.Contains("ngay_kiem_ke"))
                dgvCounts.Columns["ngay_kiem_ke"]!
                    .DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";

            HideColumn(dgvCounts, "trang_thai");
        };
    }

    private void ConfigureCountDetailGrid()
    {
        dgvCountDetails.DataBindingComplete += (_, _) =>
        {
            SetGridColumn(dgvCountDetails, "ma_lo_hang", "Mã lô", 8);
            SetGridColumn(dgvCountDetails, "ma_lo_ncc", "Mã lô NCC", 13);
            SetGridColumn(dgvCountDetails, "sku", "SKU", 12);
            SetGridColumn(dgvCountDetails, "ten_san_pham", "Tên sản phẩm", 22);
            SetGridColumn(dgvCountDetails, "so_luong_he_thong", "Tồn hệ thống", 12);
            SetGridColumn(dgvCountDetails, "so_luong_thuc_te", "Thực tế", 12);
            SetGridColumn(dgvCountDetails, "chenh_lech", "Chênh lệch", 12);
            SetGridColumn(dgvCountDetails, "ghi_chu", "Ghi chú", 18);

            FormatQuantityColumns(dgvCountDetails);
        };
    }

    private void ConfigureAdjustmentGrid()
    {
        dgvAdjustments.DataBindingComplete += (_, _) =>
        {
            SetGridColumn(dgvAdjustments, "ma_dieu_chinh", "Mã điều chỉnh", 12);
            SetGridColumn(dgvAdjustments, "ma_phieu_kiem_ke", "Mã kiểm kê", 10);
            SetGridColumn(dgvAdjustments, "ngay_dieu_chinh", "Ngày lập", 17);
            SetGridColumn(dgvAdjustments, "nguoi_lap", "Người lập", 18);
            SetGridColumn(dgvAdjustments, "nguoi_duyet", "Người duyệt", 18);
            SetGridColumn(dgvAdjustments, "trang_thai", "Trạng thái", 13);
            SetGridColumn(dgvAdjustments, "ly_do", "Lý do", 25);

            HideColumn(dgvAdjustments, "ma_nhan_vien");

            if (dgvAdjustments.Columns.Contains("ngay_dieu_chinh"))
                dgvAdjustments.Columns["ngay_dieu_chinh"]!
                    .DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";

            dgvAdjustments.CellFormatting -= AdjustmentStatusFormatting;
            dgvAdjustments.CellFormatting += AdjustmentStatusFormatting;
        };
    }

    private void ConfigureAdjustmentDetailGrid()
    {
        dgvAdjustmentDetails.DataBindingComplete += (_, _) =>
        {
            SetGridColumn(dgvAdjustmentDetails, "ma_lo_hang", "Mã lô", 8);
            SetGridColumn(dgvAdjustmentDetails, "ma_lo_ncc", "Mã lô NCC", 13);
            SetGridColumn(dgvAdjustmentDetails, "sku", "SKU", 12);
            SetGridColumn(dgvAdjustmentDetails, "ten_san_pham", "Tên sản phẩm", 20);
            SetGridColumn(dgvAdjustmentDetails, "so_luong_he_thong", "Tồn hệ thống", 12);
            SetGridColumn(dgvAdjustmentDetails, "so_luong_thuc_te", "Thực tế", 12);
            SetGridColumn(dgvAdjustmentDetails, "so_luong_dieu_chinh", "Điều chỉnh", 12);
            SetGridColumn(dgvAdjustmentDetails, "ghi_chu", "Ghi chú", 18);

            FormatQuantityColumns(dgvAdjustmentDetails);
        };
    }

    private void SetGridColumn(
        DataGridView grid,
        string name,
        string title,
        float fill)
    {
        if (!grid.Columns.Contains(name))
            return;

        grid.Columns[name]!.HeaderText = title;
        grid.Columns[name]!.FillWeight = fill;
    }

    private void HideColumn(DataGridView grid, string name)
    {
        if (grid.Columns.Contains(name))
            grid.Columns[name]!.Visible = false;
    }

    private void FormatQuantityColumns(DataGridView grid)
    {
        foreach (string name in new[]
        {
            "so_luong_he_thong",
            "so_luong_thuc_te",
            "so_luong_dieu_chinh",
            "chenh_lech"
        })
        {
            if (grid.Columns.Contains(name))
                grid.Columns[name]!.DefaultCellStyle.Format = "N3";
        }
    }

    private void AdjustmentStatusFormatting(
        object? sender,
        DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 ||
            dgvAdjustments.Columns[e.ColumnIndex].Name != "trang_thai")
            return;

        string status = Convert.ToString(e.Value) ?? "";

        if (status == "ChoDuyet")
        {
            e.Value = "Chờ duyệt";
            e.CellStyle.ForeColor = Color.DarkOrange;
            e.CellStyle.Font = new Font(AppTheme.Body, FontStyle.Bold);
            e.FormattingApplied = true;
        }
        else if (status == "DaDuyet")
        {
            e.Value = "Đã duyệt";
            e.CellStyle.ForeColor = AppTheme.Green;
            e.CellStyle.Font = new Font(AppTheme.Body, FontStyle.Bold);
            e.FormattingApplied = true;
        }
        else if (status == "DaHuy")
        {
            e.Value = "Đã hủy";
            e.CellStyle.ForeColor = AppTheme.Red;
            e.CellStyle.Font = new Font(AppTheme.Body, FontStyle.Bold);
            e.FormattingApplied = true;
        }
    }

    // ==========================================
    // TẢI PHIẾU KIỂM KÊ CHỜ ĐIỀU CHỈNH
    // ==========================================

    private void LoadPendingCounts()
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
                    COUNT(ct.ma_lo_hang) AS so_lo_kiem_ke,
                    SUM(
                        CASE WHEN ct.chenh_lech <> 0
                            THEN 1 ELSE 0 END
                    ) AS so_lo_chenh_lech,
                    pk.ghi_chu
                FROM PHIEU_KIEM_KE pk
                INNER JOIN NHAN_VIEN nv
                    ON pk.ma_nhan_vien = nv.ma_nhan_vien
                INNER JOIN CHI_TIET_KIEM_KE ct
                    ON pk.ma_phieu_kiem_ke = ct.ma_phieu_kiem_ke
                WHERE pk.trang_thai = 'ChoDuyet'
                  AND EXISTS
                  (
                      SELECT 1
                      FROM CHI_TIET_KIEM_KE x
                      WHERE x.ma_phieu_kiem_ke = pk.ma_phieu_kiem_ke
                        AND x.chenh_lech <> 0
                  )
                  AND NOT EXISTS
                  (
                      SELECT 1
                      FROM DIEU_CHINH_KHO dc
                      WHERE dc.ma_phieu_kiem_ke = pk.ma_phieu_kiem_ke
                  )
                GROUP BY
                    pk.ma_phieu_kiem_ke,
                    pk.ngay_kiem_ke,
                    nv.ho_ten,
                    pk.trang_thai,
                    pk.ghi_chu
                ORDER BY pk.ma_phieu_kiem_ke DESC;";

            using var adapter = new SqlDataAdapter(sql, connection);

            var table = new DataTable();
            adapter.Fill(table);

            dgvCounts.DataSource = table;

            if (table.Rows.Count == 0)
            {
                dgvCountDetails.DataSource = null;
                lblCountInfo.Text = "Không có phiếu kiểm kê chờ lập điều chỉnh";
            }
            else
            {
                lblCountInfo.Text =
                    $"Có {table.Rows.Count} phiếu kiểm kê đủ điều kiện lập điều chỉnh";

                if (dgvCounts.Rows.Count > 0)
                {
                    dgvCounts.Rows[0].Selected = true;

                    int id = Convert.ToInt32(
                        dgvCounts.Rows[0].Cells["ma_phieu_kiem_ke"].Value);

                    LoadCountDetails(id);
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải phiếu kiểm kê:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void LoadCountDetails(int maPhieu)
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
                WHERE ct.ma_phieu_kiem_ke = @ma_phieu
                  AND ct.chenh_lech <> 0
                ORDER BY lh.ma_lo_hang;";

            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add(
                "@ma_phieu",
                SqlDbType.Int).Value = maPhieu;

            using var adapter = new SqlDataAdapter(command);

            var table = new DataTable();
            adapter.Fill(table);

            dgvCountDetails.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải chi tiết phiếu kiểm kê:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // ==========================================
    // LẬP PHIẾU ĐIỀU CHỈNH
    // ==========================================

    private void CreateAdjustment()
    {
        try
        {
            if (dgvCounts.CurrentRow == null)
            {
                MessageBox.Show(
                    "Bạn chưa chọn phiếu kiểm kê.",
                    "Thiếu dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            int countId = Convert.ToInt32(
                dgvCounts.CurrentRow.Cells["ma_phieu_kiem_ke"].Value);

            string reason = txtReason.Text.Trim();

            if (string.IsNullOrWhiteSpace(reason))
            {
                MessageBox.Show(
                    "Vui lòng nhập lý do điều chỉnh.",
                    "Thiếu thông tin",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                txtReason.Focus();
                return;
            }

            var confirm = MessageBox.Show(
                $"Bạn muốn lập phiếu điều chỉnh từ phiếu kiểm kê #{countId}?\n\n" +
                "Tồn kho chưa thay đổi ở bước này.",
                "Xác nhận lập phiếu",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes)
                return;

            using var connection = Database.GetConnection();
            connection.Open();

            using var command = new SqlCommand(
                "dbo.sp_LapPhieuDieuChinhKho",
                connection);

            command.CommandType = CommandType.StoredProcedure;

            command.Parameters.Add(
                "@ma_phieu_kiem_ke",
                SqlDbType.Int).Value = countId;

            command.Parameters.Add(
                "@ma_nhan_vien",
                SqlDbType.Int).Value = currentUser.MaNhanVien;

            command.Parameters.Add(
                "@ly_do",
                SqlDbType.NVarChar,
                255).Value = reason;

            command.ExecuteNonQuery();

            MessageBox.Show(
                "Lập phiếu điều chỉnh thành công.\n" +
                "Phiếu đang ở trạng thái Chờ duyệt.\n" +
                "Tồn kho chưa được thay đổi.",
                "Thành công",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            LoadPendingCounts();
            LoadAdjustments();

            tabs.SelectedIndex = 1;
        }
        catch (SqlException ex)
        {
            MessageBox.Show(
                "SQL Server từ chối lập phiếu điều chỉnh:\n" + ex.Message,
                "Lỗi nghiệp vụ",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể lập phiếu điều chỉnh:\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // ==========================================
    // DANH SÁCH PHIẾU ĐIỀU CHỈNH
    // ==========================================

    private void LoadAdjustments()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
                SELECT
                    dc.ma_dieu_chinh,
                    dc.ma_phieu_kiem_ke,
                    dc.ngay_dieu_chinh,
                    nv.ho_ten AS nguoi_lap,
                    dc.ma_nhan_vien,
                    nd.ho_ten AS nguoi_duyet,
                    dc.trang_thai,
                    dc.ly_do
                FROM DIEU_CHINH_KHO dc
                INNER JOIN NHAN_VIEN nv
                    ON dc.ma_nhan_vien = nv.ma_nhan_vien
                LEFT JOIN NHAN_VIEN nd
                    ON dc.ma_nguoi_duyet = nd.ma_nhan_vien
                ORDER BY dc.ma_dieu_chinh DESC;";

            using var adapter = new SqlDataAdapter(sql, connection);

            var table = new DataTable();
            adapter.Fill(table);

            dgvAdjustments.DataSource = table;

            if (table.Rows.Count == 0)
            {
                dgvAdjustmentDetails.DataSource = null;
                lblAdjustmentInfo.Text = "Chưa có phiếu điều chỉnh";
                btnApprove.Enabled = false;
                btnPrint.Enabled = false;
            }
            else
            {
                lblAdjustmentInfo.Text =
                    $"Tổng số phiếu điều chỉnh: {table.Rows.Count}";

                if (dgvAdjustments.Rows.Count > 0)
                {
                    dgvAdjustments.Rows[0].Selected = true;

                    int id = Convert.ToInt32(
                        dgvAdjustments.Rows[0].Cells["ma_dieu_chinh"].Value);

                    LoadAdjustmentDetails(id);
                    UpdateApproveButton();
                    UpdatePrintButton();
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách phiếu điều chỉnh:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void LoadAdjustmentDetails(int maDieuChinh)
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
                    kk.so_luong_he_thong,
                    kk.so_luong_thuc_te,
                    ct.so_luong_dieu_chinh,
                    ct.ghi_chu
                FROM CHI_TIET_DIEU_CHINH_KHO ct
                INNER JOIN LO_HANG lh
                    ON ct.ma_lo_hang = lh.ma_lo_hang
                INNER JOIN SAN_PHAM sp
                    ON lh.ma_san_pham = sp.ma_san_pham
                INNER JOIN DIEU_CHINH_KHO dc
                    ON ct.ma_dieu_chinh = dc.ma_dieu_chinh
                LEFT JOIN CHI_TIET_KIEM_KE kk
                    ON kk.ma_phieu_kiem_ke = dc.ma_phieu_kiem_ke
                   AND kk.ma_lo_hang = ct.ma_lo_hang
                WHERE ct.ma_dieu_chinh = @ma_dieu_chinh
                ORDER BY lh.ma_lo_hang;";

            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add(
                "@ma_dieu_chinh",
                SqlDbType.Int).Value = maDieuChinh;

            using var adapter = new SqlDataAdapter(command);

            var table = new DataTable();
            adapter.Fill(table);

            dgvAdjustmentDetails.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải chi tiết phiếu điều chỉnh:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // ==========================================
    // DUYỆT PHIẾU
    // ==========================================

    private void UpdateApproveButton()
    {
        btnApprove.Enabled = false;

        if (dgvAdjustments.CurrentRow == null)
            return;

        string status = Convert.ToString(
            dgvAdjustments.CurrentRow.Cells["trang_thai"].Value) ?? "";

        // Quản trị viên được duyệt phiếu đang chờ duyệt,
        // kể cả phiếu do chính mình lập.
        btnApprove.Enabled = status == "ChoDuyet";
    }
    private void UpdatePrintButton()
    {
        btnPrint.Enabled =
            dgvAdjustments.CurrentRow != null &&
            dgvAdjustmentDetails.Rows.Count > 0;
    }
    private void ApproveAdjustment()
    {
        try
        {
            if (dgvAdjustments.CurrentRow == null)
                return;

            int adjustmentId = Convert.ToInt32(
                dgvAdjustments.CurrentRow.Cells["ma_dieu_chinh"].Value);

            string status = Convert.ToString(
                dgvAdjustments.CurrentRow.Cells["trang_thai"].Value) ?? "";

            if (status != "ChoDuyet")
            {
                MessageBox.Show(
                    "Chỉ phiếu đang Chờ duyệt mới được phê duyệt.",
                    "Không thể duyệt",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            
            var confirm = MessageBox.Show(
                $"Bạn xác nhận duyệt phiếu điều chỉnh #{adjustmentId}?\n\n" +
                "Thao tác này sẽ cập nhật tồn kho theo kết quả kiểm kê.",
                "Xác nhận duyệt",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirm != DialogResult.Yes)
                return;

            using var connection = Database.GetConnection();
            connection.Open();

            using var command = new SqlCommand(
                "dbo.sp_PheDuyetDieuChinhKho",
                connection);

            command.CommandType = CommandType.StoredProcedure;

            command.Parameters.Add(
                "@ma_dieu_chinh",
                SqlDbType.Int).Value = adjustmentId;

            command.Parameters.Add(
                "@ma_nguoi_duyet",
                SqlDbType.Int).Value = currentUser.MaNhanVien;

            command.ExecuteNonQuery();

            MessageBox.Show(
                "Duyệt phiếu điều chỉnh thành công.\n" +
                "Tồn kho đã được cập nhật.",
                "Thành công",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            LoadAdjustments();
            LoadPendingCounts();
        }
        catch (SqlException ex)
        {
            MessageBox.Show(
                "SQL Server từ chối duyệt phiếu:\n" + ex.Message,
                "Lỗi nghiệp vụ",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            LoadAdjustments();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể duyệt phiếu điều chỉnh:\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void PrintAdjustment()
    {
        if (dgvAdjustments.CurrentRow == null)
            return;

        if (dgvAdjustmentDetails.Rows.Count == 0)
        {
            MessageBox.Show(
                "Phiếu điều chỉnh chưa có chi tiết để in.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return;
        }

        int adjustmentId = Convert.ToInt32(
            dgvAdjustments.CurrentRow.Cells["ma_dieu_chinh"].Value);

        int currentDetailIndex = 0;
        int pageNumber = 0;

        using var document = new PrintDocument();

        document.DocumentName = $"Phieu_dieu_chinh_kho_{adjustmentId}";
        document.DefaultPageSettings.Landscape = true;
        document.DefaultPageSettings.Margins =
            new Margins(40, 40, 40, 40);

        document.PrintPage += (_, e) =>
        {
            Graphics g = e.Graphics;

            Rectangle bounds = e.MarginBounds;
            float left = bounds.Left;
            float top = bounds.Top;
            float width = bounds.Width;

            pageNumber++;

            using var titleFont = new Font(
                "Segoe UI", 17, FontStyle.Bold);

            using var headingFont = new Font(
                "Segoe UI", 10, FontStyle.Bold);

            using var normalFont = new Font(
                "Segoe UI", 9);

            using var smallFont = new Font(
                "Segoe UI", 8);

            using var boldFont = new Font(
                "Segoe UI", 9, FontStyle.Bold);

            using var center = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center
            };

            using var leftFormat = new StringFormat
            {
                Alignment = StringAlignment.Near,
                LineAlignment = StringAlignment.Center,
                Trimming = StringTrimming.EllipsisCharacter
            };

            using var borderPen = new Pen(Color.Black, 0.7f);

            float y = top;

            // TIÊU ĐỀ
            g.DrawString(
                "HƯNG LONG MINI MART",
                headingFont,
                Brushes.Black,
                new RectangleF(left, y, width, 22),
                center);

            y += 25;

            g.DrawString(
                "PHIẾU ĐIỀU CHỈNH KHO",
                titleFont,
                Brushes.Black,
                new RectangleF(left, y, width, 30),
                center);

            y += 38;

            DataGridViewRow selected = dgvAdjustments.CurrentRow;

            string GetValue(string column)
            {
                return Convert.ToString(
                    selected.Cells[column].Value) ?? "";
            }

            if (pageNumber == 1)
            {
                string ngayLap = "";

                if (DateTime.TryParse(
                    GetValue("ngay_dieu_chinh"),
                    out DateTime date))
                {
                    ngayLap = date.ToString("dd/MM/yyyy HH:mm");
                }

                string status = GetValue("trang_thai");

                status = status switch
                {
                    "ChoDuyet" => "Chờ duyệt",
                    "DaDuyet" => "Đã duyệt",
                    "DaHuy" => "Đã hủy",
                    _ => status
                };

                float half = width / 2;

                g.DrawString(
                    $"Mã phiếu: #{adjustmentId}",
                    boldFont,
                    Brushes.Black,
                    left,
                    y);

                g.DrawString(
                    $"Mã phiếu kiểm kê: #{GetValue("ma_phieu_kiem_ke")}",
                    normalFont,
                    Brushes.Black,
                    left + half,
                    y);

                y += 23;

                g.DrawString(
                    $"Ngày lập: {ngayLap}",
                    normalFont,
                    Brushes.Black,
                    left,
                    y);

                g.DrawString(
                    $"Người lập: {GetValue("nguoi_lap")}",
                    normalFont,
                    Brushes.Black,
                    left + half,
                    y);

                y += 23;

                g.DrawString(
    $"Trạng thái: {status}",
    normalFont,
    Brushes.Black,
    left,
    y);

                y += 23;

                g.DrawString(
                    $"Lý do: {GetValue("ly_do")}",
                    normalFont,
                    Brushes.Black,
                    new RectangleF(left, y, width, 35));

                y += 42;
            }
            else
            {
                g.DrawString(
                    $"Phiếu điều chỉnh #{adjustmentId} (tiếp theo)",
                    headingFont,
                    Brushes.Black,
                    left,
                    y);

                y += 30;
            }

            // BẢNG CHI TIẾT
            float[] ratios =
            {
            0.07f, 0.10f, 0.11f, 0.22f,
            0.10f, 0.10f, 0.10f, 0.20f
        };

            string[] columns =
            {
            "ma_lo_hang",
            "ma_lo_ncc",
            "sku",
            "ten_san_pham",
            "so_luong_he_thong",
            "so_luong_thuc_te",
            "so_luong_dieu_chinh",
            "ghi_chu"
        };

            string[] headers =
            {
            "Mã lô",
            "Mã lô NCC",
            "SKU",
            "Sản phẩm",
            "Tồn hệ thống",
            "Thực tế",
            "Điều chỉnh",
            "Ghi chú"
        };

            float[] columnWidths = ratios
                .Select(r => width * r)
                .ToArray();

            float rowHeight = 32;

            void DrawTableRow(
                string[] values,
                Font font,
                bool header)
            {
                float x = left;

                for (int i = 0; i < columns.Length; i++)
                {
                    RectangleF rect = new RectangleF(
                        x, y, columnWidths[i], rowHeight);

                    g.DrawRectangle(
                        borderPen,
                        rect.X,
                        rect.Y,
                        rect.Width,
                        rect.Height);

                    using var format = new StringFormat
                    {
                        Alignment = header
                            ? StringAlignment.Center
                            : (i >= 4 && i <= 6
                                ? StringAlignment.Far
                                : StringAlignment.Near),

                        LineAlignment = StringAlignment.Center,
                        Trimming = StringTrimming.EllipsisCharacter
                    };

                    RectangleF textRect = RectangleF.Inflate(
                        rect, -4, -2);

                    g.DrawString(
                        values[i],
                        font,
                        Brushes.Black,
                        textRect,
                        format);

                    x += columnWidths[i];
                }

                y += rowHeight;
            }

            DrawTableRow(headers, boldFont, true);

            float signatureReserve = 115;
            float bottomLimit =
                bounds.Bottom - signatureReserve;

            while (currentDetailIndex <
                   dgvAdjustmentDetails.Rows.Count &&
                   y + rowHeight <= bottomLimit)
            {
                DataGridViewRow row =
                    dgvAdjustmentDetails.Rows[currentDetailIndex];

                string[] values = new string[columns.Length];

                for (int i = 0; i < columns.Length; i++)
                {
                    object? raw = row.Cells[columns[i]].Value;

                    if (i >= 4 && i <= 6 &&
                        raw != null &&
                        raw != DBNull.Value &&
                        decimal.TryParse(
                            Convert.ToString(raw),
                            out decimal quantity))
                    {
                        values[i] = quantity.ToString("N3");
                    }
                    else
                    {
                        values[i] = raw == null ||
                                    raw == DBNull.Value
                            ? ""
                            : Convert.ToString(raw) ?? "";
                    }
                }

                DrawTableRow(values, normalFont, false);

                currentDetailIndex++;
            }

            bool hasMore =
                currentDetailIndex < dgvAdjustmentDetails.Rows.Count;

            // CHỮ KÝ: CHỈ HIỆN Ở TRANG CUỐI
            if (!hasMore)
            {
                float signatureY = bottomLimit + 18;
                float colWidth = width / 2;

                g.DrawString(
                    "NGƯỜI LẬP PHIẾU",
                    boldFont,
                    Brushes.Black,
                    new RectangleF(
                        left, signatureY, colWidth, 22),
                    center);

                g.DrawString(
                    "QUẢN LÝ SIÊU THỊ",
                    boldFont,
                    Brushes.Black,
                    new RectangleF(
                        left + colWidth, signatureY,
                        colWidth, 22),
                    center);

                g.DrawString(
                    "(Ký, ghi rõ họ tên)",
                    smallFont,
                    Brushes.Black,
                    new RectangleF(
                        left, signatureY + 22, colWidth, 18),
                    center);

                g.DrawString(
                    "(Ký, ghi rõ họ tên)",
                    smallFont,
                    Brushes.Black,
                    new RectangleF(
                        left + colWidth, signatureY + 22,
                        colWidth, 18),
                    center);
            }

            g.DrawString(
                $"Trang {pageNumber}",
                smallFont,
                Brushes.Gray,
                new RectangleF(
                    left, bounds.Bottom - 15, width, 15),
                center);

            e.HasMorePages = hasMore;
        };

        using var preview = new PrintPreviewDialog
        {
            Document = document,
            Width = 1100,
            Height = 800,
            StartPosition = FormStartPosition.CenterParent
        };

        preview.ShowDialog(this);
    }

}
