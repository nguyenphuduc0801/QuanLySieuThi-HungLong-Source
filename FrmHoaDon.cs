
using System.Data;
using System.Drawing;
using System.Drawing.Printing;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmHoaDon : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly TextBox txtSearch = new();
    private readonly ComboBox cmbStatus = new();
    private readonly DateTimePicker dtpFrom = new();
    private readonly DateTimePicker dtpTo = new();

    private readonly DataGridView gridInvoices = new();
    private readonly DataGridView gridDetails = new();
    private readonly DataGridView gridPayments = new();

    private readonly Label lblInvoiceInfo = new();

    private readonly PrintDocument invoicePrintDocument = new();
    private readonly PrintPreviewDialog invoicePreviewDialog = new();

    private DataTable invoicePrintHeader = new();
    private DataTable invoicePrintDetails = new();
    private DataTable invoicePrintPayments = new();

    private int? selectedInvoiceId;
    private int invoicePrintRowIndex;
    private bool isLoading;

    public FrmHoaDon(AuthenticatedUser user)
    {
        currentUser = user ?? throw new ArgumentNullException(nameof(user));

        Text = "Quản lý hóa đơn";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(950, 600);
        StartPosition = FormStartPosition.CenterScreen;

        invoicePrintDocument.DocumentName =
            "Hoa don - Hung Long Mini Mart";

        invoicePrintDocument.DefaultPageSettings.PaperSize =
            new PaperSize("K80", 315, 1200);

        invoicePrintDocument.DefaultPageSettings.Margins =
            new Margins(12, 12, 15, 15);

        invoicePrintDocument.DefaultPageSettings.Landscape = false;

        invoicePrintDocument.BeginPrint += (_, _) =>
        {
            invoicePrintRowIndex = 0;
        };

        invoicePrintDocument.PrintPage += InvoicePrintDocument_PrintPage;

        invoicePreviewDialog.Document = invoicePrintDocument;
        invoicePreviewDialog.Width = 850;
        invoicePreviewDialog.Height = 750;
        invoicePreviewDialog.StartPosition = FormStartPosition.CenterScreen;

        BuildInterface();

        Load += (_, _) => LoadInvoices();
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
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 125));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        Controls.Add(root);

        var title = new Label
        {
            Text = "TRA CỨU HÓA ĐƠN",
            Dock = DockStyle.Fill,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark,
            TextAlign = ContentAlignment.MiddleLeft
        };

        root.Controls.Add(title, 0, 0);

        BuildFilterPanel(root);
        BuildContentPanel(root);
    }

    private void BuildFilterPanel(TableLayoutPanel parent)
    {
        var filter = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 2,
            BackColor = Color.White,
            Padding = new Padding(8, 6, 8, 6)
        };

        filter.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        filter.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
        filter.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
        filter.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));

        filter.RowStyles.Add(new RowStyle(SizeType.Absolute, 25));
        filter.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));

        AddFilterLabel(filter, "Tìm kiếm", 0);
        AddFilterLabel(filter, "Từ ngày", 1);
        AddFilterLabel(filter, "Đến ngày", 2);
        AddFilterLabel(filter, "Trạng thái", 3);

        txtSearch.Dock = DockStyle.Fill;
        txtSearch.PlaceholderText =
            "Mã hóa đơn, tên khách hàng, số điện thoại...";
        txtSearch.Margin = new Padding(3, 3, 8, 3);

        txtSearch.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                LoadInvoices();
            }
        };

        filter.Controls.Add(txtSearch, 0, 1);

        dtpFrom.Dock = DockStyle.Fill;
        dtpFrom.Format = DateTimePickerFormat.Short;
        dtpFrom.ShowCheckBox = true;
        dtpFrom.Checked = false;
        dtpFrom.Margin = new Padding(3, 2, 8, 2);
        filter.Controls.Add(dtpFrom, 1, 1);

        dtpTo.Dock = DockStyle.Fill;
        dtpTo.Format = DateTimePickerFormat.Short;
        dtpTo.ShowCheckBox = true;
        dtpTo.Checked = false;
        dtpTo.Margin = new Padding(3, 2, 3, 2);
        filter.Controls.Add(dtpTo, 2, 1);

        cmbStatus.Dock = DockStyle.Fill;
        cmbStatus.DropDownStyle = ComboBoxStyle.DropDownList;
        cmbStatus.Items.AddRange(new object[]
        {
            "Tất cả",
            "Đã thanh toán"
        });
        cmbStatus.SelectedIndex = 0;
        cmbStatus.Margin = new Padding(3, 2, 3, 2);
        filter.Controls.Add(cmbStatus, 3, 1);

        cmbStatus.SelectedIndexChanged += (_, _) =>
        {
            if (IsHandleCreated && !isLoading)
                LoadInvoices();
        };

        var searchButton = AppTheme.MakeButton(
            "Tìm kiếm", AppTheme.Green, Color.White, 100);

        var reloadButton = AppTheme.MakeButton(
            "Tải lại", AppTheme.Muted, Color.White, 85);

        searchButton.Click += (_, _) => LoadInvoices();

        reloadButton.Click += (_, _) =>
        {
            txtSearch.Clear();
            dtpFrom.Checked = false;
            dtpTo.Checked = false;
            cmbStatus.SelectedIndex = 0;
            LoadInvoices();
        };

        var actions = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 38,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            BackColor = Color.White,
            Padding = new Padding(0, 2, 0, 0)
        };

        actions.Controls.Add(reloadButton);
        actions.Controls.Add(searchButton);

        var wrapper = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White
        };

        wrapper.Controls.Add(filter);
        wrapper.Controls.Add(actions);

        parent.Controls.Add(wrapper, 0, 1);
    }

    private static void AddFilterLabel(
        TableLayoutPanel parent,
        string text,
        int column)
    {
        parent.Controls.Add(new Label
        {
            Text = text,
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Muted,
            TextAlign = ContentAlignment.MiddleLeft
        }, column, 0);
    }

    private void BuildContentPanel(TableLayoutPanel parent)
    {
        var content = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0, 10, 0, 0)
        };

        content.RowStyles.Add(new RowStyle(SizeType.Percent, 48));
        content.RowStyles.Add(new RowStyle(SizeType.Percent, 52));

        parent.Controls.Add(content, 0, 2);

        ConfigureInvoiceGrid();
        content.Controls.Add(gridInvoices, 0, 0);

        var detailPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = Color.White,
            Padding = new Padding(8)
        };

        detailPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        detailPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        content.Controls.Add(detailPanel, 0, 1);

        var detailHeader = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White
        };

        lblInvoiceInfo.Text = "Chi tiết hóa đơn: Chưa chọn hóa đơn";
        lblInvoiceInfo.Dock = DockStyle.Fill;
        lblInvoiceInfo.Font = AppTheme.SubHeading;
        lblInvoiceInfo.ForeColor = AppTheme.GreenDark;
        lblInvoiceInfo.TextAlign = ContentAlignment.MiddleLeft;

        var previewButton = AppTheme.MakeButton(
            "Xem trước", AppTheme.Green, Color.White, 105);

        var printButton = AppTheme.MakeButton(
            "In hóa đơn", AppTheme.GreenDark, Color.White, 105);

        previewButton.Click += (_, _) => PreviewSelectedInvoice();
        printButton.Click += (_, _) => PrintSelectedInvoice();

        var buttonPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Right,
            Width = 230,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            BackColor = Color.White,
            Padding = new Padding(0, 3, 0, 0)
        };

        buttonPanel.Controls.Add(printButton);
        buttonPanel.Controls.Add(previewButton);

        detailHeader.Controls.Add(lblInvoiceInfo);
        detailHeader.Controls.Add(buttonPanel);

        detailPanel.Controls.Add(detailHeader, 0, 0);

        var tabs = new TabControl
        {
            Dock = DockStyle.Fill,
            Font = AppTheme.Body
        };

        var tabDetails = new TabPage("Chi tiết sản phẩm");
        var tabPayments = new TabPage("Thanh toán");

        ConfigureDetailGrid();
        ConfigurePaymentGrid();

        tabDetails.Controls.Add(gridDetails);
        tabPayments.Controls.Add(gridPayments);

        tabs.TabPages.Add(tabDetails);
        tabs.TabPages.Add(tabPayments);

        detailPanel.Controls.Add(tabs, 0, 1);
    }

    private void ConfigureInvoiceGrid()
    {
        gridInvoices.Dock = DockStyle.Fill;
        gridInvoices.ReadOnly = true;
        gridInvoices.AllowUserToAddRows = false;
        gridInvoices.AllowUserToDeleteRows = false;
        gridInvoices.AutoGenerateColumns = false;
        gridInvoices.SelectionMode =
            DataGridViewSelectionMode.FullRowSelect;
        gridInvoices.MultiSelect = false;
        gridInvoices.RowHeadersVisible = false;
        gridInvoices.BackgroundColor = Color.White;
        gridInvoices.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;

        AppTheme.StyleGrid(gridInvoices);

        AddColumn(gridInvoices, "ma_hoa_don", "Mã HĐ", 55);
        AddColumn(gridInvoices, "ngay_lap", "Ngày lập", 115);
        AddColumn(gridInvoices, "ten_khach_hang", "Khách hàng", 120);
        AddColumn(gridInvoices, "ten_nhan_vien", "Nhân viên", 120);
        AddColumn(gridInvoices, "tong_tien_hang", "Tiền hàng", 85);
        AddColumn(gridInvoices, "tong_giam_gia", "Giảm giá", 75);
        AddColumn(gridInvoices, "tong_thanh_toan", "Thanh toán", 90);
        AddColumn(gridInvoices, "trang_thai", "Trạng thái", 85);

        gridInvoices.Columns["ngay_lap"]!.DefaultCellStyle.Format =
            "dd/MM/yyyy HH:mm";

        foreach (string name in new[]
        {
            "tong_tien_hang",
            "tong_giam_gia",
            "tong_thanh_toan"
        })
        {
            gridInvoices.Columns[name]!.DefaultCellStyle.Format = "N0";
            gridInvoices.Columns[name]!.DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }

        gridInvoices.SelectionChanged += (_, _) =>
        {
            if (!isLoading)
                LoadSelectedInvoice();
        };
    }

    private void ConfigureDetailGrid()
    {
        gridDetails.Dock = DockStyle.Fill;
        gridDetails.ReadOnly = true;
        gridDetails.AllowUserToAddRows = false;
        gridDetails.AllowUserToDeleteRows = false;
        gridDetails.AutoGenerateColumns = false;
        gridDetails.SelectionMode =
            DataGridViewSelectionMode.FullRowSelect;
        gridDetails.MultiSelect = false;
        gridDetails.RowHeadersVisible = false;
        gridDetails.BackgroundColor = Color.White;
        gridDetails.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;

        AppTheme.StyleGrid(gridDetails);

        AddColumn(gridDetails, "ma_san_pham", "Mã SP", 65);
        AddColumn(gridDetails, "sku", "SKU", 90);
        AddColumn(gridDetails, "ten_san_pham", "Sản phẩm", 180);
        AddColumn(gridDetails, "don_vi_tinh", "ĐVT", 55);
        AddColumn(gridDetails, "so_luong", "Số lượng", 75);
        AddColumn(gridDetails, "don_gia_ban", "Đơn giá", 90);
        AddColumn(gridDetails, "tien_giam_gia", "Giảm giá", 85);
        AddColumn(gridDetails, "thanh_tien", "Thành tiền", 95);

        gridDetails.Columns["so_luong"]!.DefaultCellStyle.Format =
            "0.###";

        foreach (string name in new[]
        {
            "don_gia_ban",
            "tien_giam_gia",
            "thanh_tien"
        })
        {
            gridDetails.Columns[name]!.DefaultCellStyle.Format = "N0";
        }
    }

    private void ConfigurePaymentGrid()
    {
        gridPayments.Dock = DockStyle.Fill;
        gridPayments.ReadOnly = true;
        gridPayments.AllowUserToAddRows = false;
        gridPayments.AllowUserToDeleteRows = false;
        gridPayments.AutoGenerateColumns = false;
        gridPayments.SelectionMode =
            DataGridViewSelectionMode.FullRowSelect;
        gridPayments.MultiSelect = false;
        gridPayments.RowHeadersVisible = false;
        gridPayments.BackgroundColor = Color.White;
        gridPayments.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;

        AppTheme.StyleGrid(gridPayments);

        AddColumn(gridPayments, "ma_thanh_toan", "Mã TT", 55);
        AddColumn(gridPayments, "phuong_thuc", "Phương thức", 100);
        AddColumn(gridPayments, "so_tien", "Số tiền", 90);
        AddColumn(gridPayments, "ma_giao_dich", "Mã giao dịch", 130);
        AddColumn(gridPayments, "trang_thai", "Trạng thái", 85);
        AddColumn(gridPayments, "ngay_thanh_toan", "Ngày thanh toán", 120);
        AddColumn(gridPayments, "ghi_chu", "Ghi chú", 120);

        gridPayments.Columns["so_tien"]!.DefaultCellStyle.Format = "N0";
        gridPayments.Columns["ngay_thanh_toan"]!.DefaultCellStyle.Format =
            "dd/MM/yyyy HH:mm";
    }

    private static void AddColumn(
        DataGridView grid,
        string name,
        string header,
        float fillWeight)
    {
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = name,
            DataPropertyName = name,
            HeaderText = header,
            FillWeight = fillWeight,
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.Automatic
        });
    }

    private void LoadInvoices()
    {
        if (isLoading)
            return;

        if (dtpFrom.Checked && dtpTo.Checked &&
            dtpFrom.Value.Date > dtpTo.Value.Date)
        {
            MessageBox.Show(
                "Ngày bắt đầu không được lớn hơn ngày kết thúc.");
            return;
        }

        try
        {
            isLoading = true;
            selectedInvoiceId = null;

            using var connection = Database.GetConnection();

            using var command = new SqlCommand(@"
                SELECT
                    hd.ma_hoa_don,
                    hd.ngay_lap,
                    ISNULL(kh.ho_ten, N'Khách lẻ') AS ten_khach_hang,
                    nv.ho_ten AS ten_nhan_vien,
                    hd.tong_tien_hang,
                    hd.tong_giam_gia,
                    hd.tong_thanh_toan,
                    CASE
                        WHEN hd.trang_thai = N'DaThanhToan'
                            THEN N'Đã thanh toán'
                        WHEN hd.trang_thai = N'DaHuy'
                            THEN N'Đã hủy'
                        WHEN hd.trang_thai = N'ChoThanhToan'
                            THEN N'Chờ thanh toán'
                        ELSE hd.trang_thai
                    END AS trang_thai
                FROM dbo.HOA_DON hd
                LEFT JOIN dbo.KHACH_HANG kh
                    ON hd.ma_khach_hang = kh.ma_khach_hang
                INNER JOIN dbo.NHAN_VIEN nv
                    ON hd.ma_nhan_vien = nv.ma_nhan_vien
                WHERE
                    (
                        @keyword = N''
                        OR CONVERT(VARCHAR(20), hd.ma_hoa_don) = @keyword
                        OR kh.ho_ten LIKE @pattern
                        OR kh.so_dien_thoai LIKE @pattern
                    )
                    AND
                    (
                        @fromDate IS NULL
                        OR hd.ngay_lap >= @fromDate
                    )
                    AND
                    (
                        @toDate IS NULL
                        OR hd.ngay_lap < DATEADD(DAY, 1, @toDate)
                    )
                    AND
                    (
                        @status = N'Tất cả'
                        OR hd.trang_thai = @status
                    )
                ORDER BY hd.ngay_lap DESC, hd.ma_hoa_don DESC;",
                connection);

            string keyword = txtSearch.Text.Trim();

            command.Parameters.Add(
                "@keyword", SqlDbType.NVarChar, 200).Value = keyword;

            command.Parameters.Add(
                "@pattern", SqlDbType.NVarChar, 202).Value =
                "%" + keyword + "%";

            command.Parameters.Add(
                "@fromDate", SqlDbType.Date).Value =
                dtpFrom.Checked
                    ? dtpFrom.Value.Date
                    : DBNull.Value;

            command.Parameters.Add(
                "@toDate", SqlDbType.Date).Value =
                dtpTo.Checked
                    ? dtpTo.Value.Date
                    : DBNull.Value;

            string selectedStatus =
                cmbStatus.SelectedItem?.ToString() ?? "Tất cả";

            string databaseStatus =
                selectedStatus == "Đã thanh toán"
                    ? "DaThanhToan"
                    : "Tất cả";

            command.Parameters.Add(
                "@status", SqlDbType.NVarChar, 30).Value =
                databaseStatus;

            var table = new DataTable();

            using var adapter = new SqlDataAdapter(command);
            adapter.Fill(table);

            gridInvoices.DataSource = table;

            if (table.Rows.Count == 0)
            {
                lblInvoiceInfo.Text =
                    "Không tìm thấy hóa đơn phù hợp.";

                gridDetails.DataSource = null;
                gridPayments.DataSource = null;
            }
            else
            {
                gridInvoices.ClearSelection();

                gridInvoices.Rows[0].Selected = true;
                gridInvoices.CurrentCell =
                    gridInvoices.Rows[0].Cells["ma_hoa_don"];

                LoadSelectedInvoice();
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách hóa đơn.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        finally
        {
            isLoading = false;
        }
    }

    private void LoadSelectedInvoice()
    {
        if (gridInvoices.CurrentRow == null ||
            gridInvoices.CurrentRow.Cells["ma_hoa_don"].Value == null)
        {
            return;
        }

        int invoiceId = Convert.ToInt32(
            gridInvoices.CurrentRow.Cells["ma_hoa_don"].Value);

        if (selectedInvoiceId == invoiceId)
            return;

        selectedInvoiceId = invoiceId;

        lblInvoiceInfo.Text = "Chi tiết hóa đơn #" + invoiceId;

        LoadInvoiceDetails(invoiceId);
        LoadInvoicePayments(invoiceId);
    }

    private void LoadInvoiceDetails(int invoiceId)
    {
        try
        {
            using var connection = Database.GetConnection();

            using var command = new SqlCommand(@"
                SELECT
                    ct.ma_san_pham,
                    sp.sku,
                    sp.ten_san_pham,
                    sp.don_vi_tinh,
                    ct.so_luong,
                    ct.don_gia_ban,
                    ct.tien_giam_gia,
                    ct.thanh_tien
                FROM dbo.CHI_TIET_HOA_DON ct
                INNER JOIN dbo.SAN_PHAM sp
                    ON ct.ma_san_pham = sp.ma_san_pham
                WHERE ct.ma_hoa_don = @invoiceId
                ORDER BY ct.ma_chi_tiet_hoa_don;",
                connection);

            command.Parameters.Add(
                "@invoiceId", SqlDbType.Int).Value = invoiceId;

            var table = new DataTable();

            using var adapter = new SqlDataAdapter(command);
            adapter.Fill(table);

            gridDetails.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải chi tiết hóa đơn.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void LoadInvoicePayments(int invoiceId)
    {
        try
        {
            using var connection = Database.GetConnection();

            using var command = new SqlCommand(@"
                SELECT
                    ma_thanh_toan,
                    phuong_thuc,
                    so_tien,
                    ma_giao_dich,
                    CASE
                        WHEN trang_thai = N'DaThanhToan'
                            THEN N'Đã thanh toán'
                        WHEN trang_thai = N'DaHuy'
                            THEN N'Đã hủy'
                        WHEN trang_thai = N'ChoThanhToan'
                            THEN N'Chờ thanh toán'
                        ELSE trang_thai
                    END AS trang_thai,
                    ngay_thanh_toan,
                    ghi_chu
                FROM dbo.THANH_TOAN
                WHERE ma_hoa_don = @invoiceId
                ORDER BY ma_thanh_toan;",
                connection);

            command.Parameters.Add(
                "@invoiceId", SqlDbType.Int).Value = invoiceId;

            var table = new DataTable();

            using var adapter = new SqlDataAdapter(command);
            adapter.Fill(table);

            gridPayments.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải thông tin thanh toán.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =========================================================
    // CHUẨN BỊ DỮ LIỆU IN
    // =========================================================

    private bool PrepareInvoiceForPrinting()
    {
        if (selectedInvoiceId == null)
        {
            MessageBox.Show(
                "Vui lòng chọn hóa đơn cần xem hoặc in.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            return false;
        }

        try
        {
            int invoiceId = selectedInvoiceId.Value;

            using var connection = Database.GetConnection();

            using (var command = new SqlCommand(@"
                SELECT
                    hd.ma_hoa_don,
                    hd.ngay_lap,
                    hd.tong_tien_hang,
                    hd.tong_giam_gia,
                    hd.tong_thanh_toan,
                    hd.trang_thai,
                    ISNULL(kh.ho_ten, N'Khách lẻ') AS ten_khach_hang,
                    ISNULL(kh.so_dien_thoai, N'') AS so_dien_thoai,
                    nv.ho_ten AS ten_nhan_vien
                FROM dbo.HOA_DON hd
                LEFT JOIN dbo.KHACH_HANG kh
                    ON hd.ma_khach_hang = kh.ma_khach_hang
                INNER JOIN dbo.NHAN_VIEN nv
                    ON hd.ma_nhan_vien = nv.ma_nhan_vien
                WHERE hd.ma_hoa_don = @invoiceId;",
                connection))
            {
                command.Parameters.Add(
                    "@invoiceId", SqlDbType.Int).Value = invoiceId;

                invoicePrintHeader = new DataTable();

                using var adapter = new SqlDataAdapter(command);
                adapter.Fill(invoicePrintHeader);
            }

            if (invoicePrintHeader.Rows.Count == 0)
            {
                MessageBox.Show("Không tìm thấy thông tin hóa đơn.");
                return false;
            }

            using (var command = new SqlCommand(@"
                SELECT
                    ct.ma_san_pham,
                    sp.sku,
                    sp.ten_san_pham,
                    sp.don_vi_tinh,
                    ct.so_luong,
                    ct.don_gia_ban,
                    ct.tien_giam_gia,
                    ct.thanh_tien
                FROM dbo.CHI_TIET_HOA_DON ct
                INNER JOIN dbo.SAN_PHAM sp
                    ON ct.ma_san_pham = sp.ma_san_pham
                WHERE ct.ma_hoa_don = @invoiceId
                ORDER BY ct.ma_chi_tiet_hoa_don;",
                connection))
            {
                command.Parameters.Add(
                    "@invoiceId", SqlDbType.Int).Value = invoiceId;

                invoicePrintDetails = new DataTable();

                using var adapter = new SqlDataAdapter(command);
                adapter.Fill(invoicePrintDetails);
            }

            using (var command = new SqlCommand(@"
                SELECT
                    ma_thanh_toan,
                    phuong_thuc,
                    so_tien,
                    ma_giao_dich,
                    trang_thai,
                    ngay_thanh_toan,
                    ghi_chu
                FROM dbo.THANH_TOAN
                WHERE ma_hoa_don = @invoiceId
                ORDER BY ma_thanh_toan;",
                connection))
            {
                command.Parameters.Add(
                    "@invoiceId", SqlDbType.Int).Value = invoiceId;

                invoicePrintPayments = new DataTable();

                using var adapter = new SqlDataAdapter(command);
                adapter.Fill(invoicePrintPayments);
            }

            if (invoicePrintDetails.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Hóa đơn không có chi tiết sản phẩm.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                return false;
            }

            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể chuẩn bị dữ liệu hóa đơn.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);

            return false;
        }
    }
    public void PreviewInvoice(int invoiceId)
    {
        selectedInvoiceId = invoiceId;
        PreviewSelectedInvoice();
    }
    private void PreviewSelectedInvoice()
    {
        if (!PrepareInvoiceForPrinting())
            return;

        try
        {
            invoicePreviewDialog.Document = invoicePrintDocument;
            invoicePreviewDialog.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể xem trước hóa đơn.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void PrintSelectedInvoice()
    {
        if (!PrepareInvoiceForPrinting())
            return;

        using var dialog = new PrintDialog
        {
            Document = invoicePrintDocument,
            UseEXDialog = true,
            AllowSomePages = true,
            AllowSelection = false
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            invoicePrintDocument.Print();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể in hóa đơn.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =========================================================
    // HÀM CHUYỂN ĐỔI TÊN PHƯƠNG THỨC THANH TOÁN
    // =========================================================

    private static string GetPaymentMethodName(string method)
    {
        return method.Trim() switch
        {
            "TienMat" => "Tiền mặt",
            "ChuyenKhoan" => "Chuyển khoản",
            "TheNganHang" => "Thẻ ngân hàng",
            "QR" => "Thanh toán QR",
            "Tiền mặt" => "Tiền mặt",
            "Chuyển khoản" => "Chuyển khoản",
            "Thẻ ngân hàng" => "Thẻ ngân hàng",
            "Thanh toán QR" => "Thanh toán QR",
            _ => method
        };
    }

    // =========================================================
    // CÁC HÀM VẼ HÓA ĐƠN NHIỆT 80MM
    // =========================================================

    private static void DrawDashedLine(
        Graphics g,
        float x,
        float y,
        float width)
    {
        using var pen = new Pen(Color.Black, 0.7f)
        {
            DashPattern = new float[] { 3, 2 }
        };

        g.DrawLine(pen, x, y, x + width, y);
    }

    private static float DrawWrappedText(
        Graphics g,
        string text,
        Font font,
        Brush brush,
        float x,
        float y,
        float width,
        float lineHeight)
    {
        if (string.IsNullOrWhiteSpace(text))
            return lineHeight;

        using var format = new StringFormat
        {
            Trimming = StringTrimming.Word,
            FormatFlags = StringFormatFlags.LineLimit
        };

        SizeF measured = g.MeasureString(
            text,
            font,
            new SizeF(width, 1000),
            format);

        float height = Math.Max(lineHeight, measured.Height);

        g.DrawString(
            text,
            font,
            brush,
            new RectangleF(x, y, width, height),
            format);

        return height;
    }


    private void InvoicePrintDocument_PrintPage(
        object? sender,
        PrintPageEventArgs e)
    {
        if (invoicePrintHeader.Rows.Count == 0)
        {
            e.HasMorePages = false;
            return;
        }

        Graphics g = e.Graphics;

        float left = e.MarginBounds.Left;
        float width = e.MarginBounds.Width;
        float y = e.MarginBounds.Top;

        DataRow header = invoicePrintHeader.Rows[0];

        using var shopFont = new Font("Arial", 15, FontStyle.Bold);
        using var titleFont = new Font("Arial", 10, FontStyle.Bold);
        using var boldFont = new Font("Arial", 8.5f, FontStyle.Bold);
        using var normalFont = new Font("Arial", 8.5f);
        using var smallFont = new Font("Arial", 7.5f);
        using var totalFont = new Font("Arial", 9, FontStyle.Bold);

        using var center = new StringFormat
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center
        };

        using var rightAlign = new StringFormat
        {
            Alignment = StringAlignment.Far,
            LineAlignment = StringAlignment.Near,
            FormatFlags = StringFormatFlags.NoWrap
        };

        using var leftAlign = new StringFormat
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Near,
            FormatFlags = StringFormatFlags.NoWrap
        };

        // ĐẦU HÓA ĐƠN

        g.DrawString(
            "HƯNG LONG",
            shopFont,
            Brushes.Black,
            new RectangleF(left, y, width, 25),
            center);

        y += 24;

        g.DrawString(
            "MINI MART",
            titleFont,
            Brushes.Black,
            new RectangleF(left, y, width, 18),
            center);

        y += 19;

        g.DrawString(
            "CỬA HÀNG TIỆN LỢI",
            smallFont,
            Brushes.Black,
            new RectangleF(left, y, width, 16),
            center);

        y += 18;

        DrawDashedLine(g, left, y, width);
        y += 8;

        g.DrawString(
            "HÓA ĐƠN BÁN HÀNG",
            titleFont,
            Brushes.Black,
            new RectangleF(left, y, width, 20),
            center);

        y += 23;

        // THÔNG TIN HÓA ĐƠN

        int invoiceId = Convert.ToInt32(header["ma_hoa_don"]);
        DateTime invoiceDate = Convert.ToDateTime(header["ngay_lap"]);

        g.DrawString(
            $"Số HĐ: HD{invoiceId:D5}",
            boldFont,
            Brushes.Black,
            left,
            y);

        y += 17;

        g.DrawString(
            $"Ngày: {invoiceDate:dd/MM/yyyy HH:mm}",
            normalFont,
            Brushes.Black,
            left,
            y);

        y += 17;

        string employee =
            Convert.ToString(header["ten_nhan_vien"]) ?? "";

        y += DrawWrappedText(
            g, "Thu ngân: " + employee,
            normalFont, Brushes.Black,
            left, y, width, 16);

        string customer =
            Convert.ToString(header["ten_khach_hang"]) ?? "Khách lẻ";

        string phone =
            Convert.ToString(header["so_dien_thoai"]) ?? "";

        y += DrawWrappedText(
            g, "Khách hàng: " + customer,
            normalFont, Brushes.Black,
            left, y, width, 16);

        y += DrawWrappedText(
            g,
            "Điện thoại: " +
            (string.IsNullOrWhiteSpace(phone)
                ? "Không cung cấp"
                : phone),
            normalFont, Brushes.Black,
            left, y, width, 16);

        y += 5;

        DrawDashedLine(g, left, y, width);
        y += 8;

        // CHIA CỘT SẢN PHẨM (chừa padding nhỏ giữa các cột để số không dính nhau)
        float gap = 4f;
        float productWidth = width * 0.37f;
        float unitWidth = width * 0.12f;
        float quantityWidth = width * 0.10f;
        float priceWidth = width * 0.19f;
        float totalWidth = width - productWidth - unitWidth - quantityWidth - priceWidth;

        float productX = left;
        float unitX = productX + productWidth;
        float quantityX = unitX + unitWidth;
        float priceX = quantityX + quantityWidth;
        float totalX = priceX + priceWidth;

        float columnHeight = 18;

        g.DrawString("SẢN PHẨM", boldFont, Brushes.Black,
            new RectangleF(productX, y, productWidth - gap, columnHeight), leftAlign);

        g.DrawString("ĐVT", boldFont, Brushes.Black,
            new RectangleF(unitX, y, unitWidth - gap, columnHeight), leftAlign);

        g.DrawString("SL", boldFont, Brushes.Black,
            new RectangleF(quantityX, y, quantityWidth - gap, columnHeight), rightAlign);

        g.DrawString("Đ.GIÁ", boldFont, Brushes.Black,
            new RectangleF(priceX, y, priceWidth - gap, columnHeight), rightAlign);

        g.DrawString("T.TIỀN", boldFont, Brushes.Black,
            new RectangleF(totalX, y, totalWidth, columnHeight), rightAlign);

        y += columnHeight + 3;

        // CHI TIẾT SẢN PHẨM
        using var productWrapFormat = new StringFormat
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Near,
            Trimming = StringTrimming.Word
        };

        while (invoicePrintRowIndex < invoicePrintDetails.Rows.Count)
        {
            DataRow row = invoicePrintDetails.Rows[invoicePrintRowIndex];

            string productName = Convert.ToString(row["ten_san_pham"]) ?? "";
            string unit = Convert.ToString(row["don_vi_tinh"]) ?? "";
            decimal qtyVal = Convert.ToDecimal(row["so_luong"]);
            string quantity = qtyVal % 1 == 0 ? qtyVal.ToString("N0") : qtyVal.ToString("0.##");
            decimal unitPrice = Convert.ToDecimal(row["don_gia_ban"]);
            decimal discount = Convert.ToDecimal(row["tien_giam_gia"]);
            decimal lineTotal = Convert.ToDecimal(row["thanh_tien"]);

            float prodDrawWidth = productWidth - gap;
            SizeF productSize = g.MeasureString(
                productName,
                smallFont,
                new SizeF(prodDrawWidth, 1000),
                productWrapFormat);

            float productHeight = Math.Max(16f, (float)Math.Ceiling(productSize.Height) + 2f);
            float discountHeight = discount > 0 ? 15f : 0f;
            float requiredHeight = productHeight + discountHeight + 5f;

            if (y + requiredHeight + 165 > e.MarginBounds.Bottom)
            {
                e.HasMorePages = true;
                return;
            }

            // Tên sản phẩm được phép xuống dòng theo từ (Word)
            g.DrawString(
                productName,
                smallFont,
                Brushes.Black,
                new RectangleF(productX, y, prodDrawWidth, productHeight),
                productWrapFormat);

            float valueHeight = 16f;

            g.DrawString(
                unit,
                smallFont,
                Brushes.Black,
                new RectangleF(unitX, y, unitWidth - gap, valueHeight),
                leftAlign);

            g.DrawString(
                quantity,
                smallFont,
                Brushes.Black,
                new RectangleF(quantityX, y, quantityWidth - gap, valueHeight),
                rightAlign);

            g.DrawString(
                unitPrice.ToString("N0"),
                smallFont,
                Brushes.Black,
                new RectangleF(priceX, y, priceWidth - gap, valueHeight),
                rightAlign);

            g.DrawString(
                lineTotal.ToString("N0"),
                smallFont,
                Brushes.Black,
                new RectangleF(totalX, y, totalWidth, valueHeight),
                rightAlign);

            y += productHeight;

            if (discount > 0)
            {
                g.DrawString(
                    $"Giảm giá: {discount:N0} VNĐ",
                    smallFont,
                    Brushes.Black,
                    left + 5,
                    y);

                y += discountHeight;
            }

            y += 5;
            invoicePrintRowIndex++;
        }

        // TỔNG TIỀN

        decimal totalGoods =
            Convert.ToDecimal(header["tong_tien_hang"]);

        decimal totalDiscount =
            Convert.ToDecimal(header["tong_giam_gia"]);

        decimal totalPayment =
            Convert.ToDecimal(header["tong_thanh_toan"]);

        if (y + 165 > e.MarginBounds.Bottom)
        {
            e.HasMorePages = true;
            return;
        }

        y += 4;

        g.DrawString(
            "Tổng tiền hàng",
            boldFont,
            Brushes.Black,
            left,
            y);

        g.DrawString(
            totalGoods.ToString("N0"),
            boldFont,
            Brushes.Black,
            new RectangleF(left, y, width, 16),
            rightAlign);

        y += 19;

        g.DrawString(
            "Tổng giảm giá",
            normalFont,
            Brushes.Black,
            left,
            y);

        g.DrawString(
            totalDiscount.ToString("N0"),
            normalFont,
            Brushes.Black,
            new RectangleF(left, y, width, 16),
            rightAlign);

        y += 20;

        DrawDashedLine(g, left, y, width);
        y += 7;

        // TỔNG THANH TOÁN: VẼ TRÊN CÙNG MỘT HÀNG

        float summaryHeight = 22;

        g.DrawString(
            "TỔNG THANH TOÁN",
            totalFont,
            Brushes.Black,
            left,
            y);

        g.DrawString(
            totalPayment.ToString("N0") + " VNĐ",
            totalFont,
            Brushes.Black,
            new RectangleF(left, y, width, summaryHeight),
            rightAlign);

        y += 26;

        // PHƯƠNG THỨC THANH TOÁN

        if (invoicePrintPayments.Rows.Count > 0)
        {
            foreach (DataRow payment in invoicePrintPayments.Rows)
            {
                string method =
                    Convert.ToString(payment["phuong_thuc"]) ?? "";

                string methodName = GetPaymentMethodName(method);

                float paymentHeight = DrawWrappedText(
                    g,
                    "Phương thức thanh toán: " + methodName,
                    normalFont,
                    Brushes.Black,
                    left,
                    y,
                    width,
                    16);

                y += paymentHeight;
            }
        }
        else
        {
            g.DrawString(
                "Phương thức thanh toán: Chưa có thông tin",
                normalFont,
                Brushes.Black,
                left,
                y);

            y += 17;
        }

        y += 8;

        DrawDashedLine(g, left, y, width);
        y += 10;

        // LỜI CẢM ƠN

        g.DrawString(
            "CẢM ƠN QUÝ KHÁCH!",
            titleFont,
            Brushes.Black,
            new RectangleF(left, y, width, 20),
            center);

        y += 21;

        g.DrawString(
            "Hẹn gặp lại quý khách.",
            normalFont,
            Brushes.Black,
            new RectangleF(left, y, width, 18),
            center);

        e.HasMorePages = false;
    }



    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        invoicePrintDocument.Dispose();
        invoicePreviewDialog.Dispose();

        base.OnFormClosed(e);
    }
}
