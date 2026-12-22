using System.Data;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Globalization;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmBaoCao : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly DateTimePicker dtFrom = new();
    private readonly DateTimePicker dtTo = new();
    private readonly NumericUpDown numExpiryDays = new();
    private readonly NumericUpDown numLowStock = new();
    private readonly Label lblRevenue = new();
    private readonly Label lblInvoices = new();
    private readonly Label lblQuantity = new();

    private readonly DataGridView gridRevenue = new();
    private readonly DataGridView gridBestSelling = new();
    private readonly DataGridView gridInventory = new();
    private readonly DataGridView gridExpiringLots = new();
    private readonly DataGridView gridLowStock = new();
    private readonly Panel revenueChart = new();

    private readonly PrintDocument printDocument = new();
    private readonly PrintPreviewDialog printPreviewDialog = new();
    private readonly TabControl reportTabs = new();

    private DataTable revenueData = new();
    private DataTable printData = new();

    private int printRowIndex;
    private int printPageNumber;

    private string printTitle = "";
    private bool printIsRevenue;
    private bool printNeedsSignature;
    private decimal totalRevenue;
    private int totalInvoices;
    private decimal totalQuantity;

    private static readonly CultureInfo ViCulture =
        CultureInfo.GetCultureInfo("vi-VN");

    public FrmBaoCao(AuthenticatedUser user)
    {
        currentUser = user ?? throw new ArgumentNullException(nameof(user));

        Text = "Báo cáo thống kê";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(850, 600);
        Size = new Size(1150, 750);

        BuildInterface();

        printDocument.BeginPrint += (_, _) =>
        {
            printRowIndex = 0;
            printPageNumber = 0;
        };

        printDocument.PrintPage += PrintDocument_PrintPage;

        printDocument.DefaultPageSettings.PaperSize =
            new PaperSize("A4", 827, 1169);

        printDocument.DefaultPageSettings.Landscape = false;

        printDocument.DefaultPageSettings.Margins =
            new Margins(40, 40, 45, 45);

        printPreviewDialog.Document = printDocument;
        printPreviewDialog.Width = 1000;
        printPreviewDialog.Height = 750;

        Load += (_, _) => LoadReports();
    }

    // =====================================================
    // GIAO DIỆN
    // =====================================================

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(12),
            BackColor = AppTheme.Canvas
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 75));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 115));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        Controls.Add(root);

        root.Controls.Add(new Label
        {
            Text = "BÁO CÁO VÀ THỐNG KÊ",
            Dock = DockStyle.Fill,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark,
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);

        BuildFilter(root);
        BuildMetrics(root);
        BuildReportTabs(root);
    }

    private void BuildFilter(TableLayoutPanel root)
    {
        var panel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Padding = new Padding(10),
            WrapContents = false,
            FlowDirection = FlowDirection.LeftToRight
        };

        root.Controls.Add(panel, 0, 1);

        panel.Controls.Add(CreateFilterLabel("Từ ngày"));

        dtFrom.Format = DateTimePickerFormat.Short;
        dtFrom.Value = DateTime.Today.AddDays(-30);
        dtFrom.Width = 115;
        panel.Controls.Add(dtFrom);

        panel.Controls.Add(CreateFilterLabel("Đến ngày"));

        dtTo.Format = DateTimePickerFormat.Short;
        dtTo.Value = DateTime.Today;
        dtTo.Width = 115;
        panel.Controls.Add(dtTo);
        panel.Controls.Add(CreateFilterLabel("Cảnh báo trước"));

        numExpiryDays.Minimum = 1;
        numExpiryDays.Maximum = 365;
        numExpiryDays.Value = 30;
        numExpiryDays.Width = 65;
        numExpiryDays.Height = 30;
        numExpiryDays.Margin = new Padding(3, 8, 3, 3);

        panel.Controls.Add(numExpiryDays);

        panel.Controls.Add(CreateFilterLabel("ngày"));
        panel.Controls.Add(CreateFilterLabel("Ngưỡng hàng sắp hết"));

        numLowStock.Minimum = 0;
        numLowStock.Maximum = 1000000;
        numLowStock.Value = 10;
        numLowStock.Width = 75;
        numLowStock.Height = 30;
        numLowStock.ThousandsSeparator = true;
        numLowStock.Margin = new Padding(3, 8, 3, 3);

        panel.Controls.Add(numLowStock);
        var btnUpdate = AppTheme.MakeButton(
            "Cập nhật", AppTheme.Green, Color.White, 150);

        btnUpdate.Height = 32;
        btnUpdate.Margin = new Padding(12, 8, 3, 3);
        btnUpdate.Click += (_, _) => LoadReports();
        panel.Controls.Add(btnUpdate);

        var btnPreview = AppTheme.MakeButton(
            "Xem trước",
            Color.FromArgb(55, 110, 160),
            Color.White, 135);

        btnPreview.Height = 32;
        btnPreview.Margin = new Padding(5, 8, 3, 3);
        btnPreview.Click += (_, _) => PreviewReport();
        panel.Controls.Add(btnPreview);

        var btnPrint = AppTheme.MakeButton(
            "In báo cáo",
            Color.FromArgb(80, 90, 100),
            Color.White, 110);

        btnPrint.Height = 32;
        btnPrint.Margin = new Padding(5, 8, 3, 3);
        btnPrint.Click += (_, _) => PrintReport();
        panel.Controls.Add(btnPrint);
    }

    private static Label CreateFilterLabel(string text)
    {
        return new Label
        {
            Text = text,
            AutoSize = true,
            TextAlign = ContentAlignment.MiddleCenter,
            Margin = new Padding(10, 12, 5, 3),
            ForeColor = AppTheme.Ink
        };
    }

    private void BuildMetrics(TableLayoutPanel root)
    {
        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            RowCount = 1,
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0, 5, 0, 5)
        };

        for (int i = 0; i < 3; i++)
        {
            panel.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 33.33f));
        }

        root.Controls.Add(panel, 0, 2);

        AddMetric(panel, "TỔNG DOANH THU", lblRevenue, 0);
        AddMetric(panel, "TỔNG SỐ HÓA ĐƠN", lblInvoices, 1);
        AddMetric(panel, "SẢN PHẨM ĐÃ BÁN", lblQuantity, 2);
    }

    private static void AddMetric(
        TableLayoutPanel parent,
        string title,
        Label value,
        int column)
    {
        var card = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Margin = new Padding(4),
            Padding = new Padding(12)
        };

        var heading = new Label
        {
            Text = title,
            Dock = DockStyle.Top,
            Height = 25,
            ForeColor = AppTheme.Muted,
            TextAlign = ContentAlignment.MiddleLeft
        };

        value.Dock = DockStyle.Fill;
        value.Font = new Font("Segoe UI", 17, FontStyle.Bold);
        value.ForeColor = AppTheme.GreenDark;
        value.TextAlign = ContentAlignment.MiddleLeft;

        card.Controls.Add(value);
        card.Controls.Add(heading);

        parent.Controls.Add(card, column, 0);
    }
    private void ReportTabs_DrawItem(object? sender, DrawItemEventArgs e)
    {
        TabPage tab = reportTabs.TabPages[e.Index];

        bool isSelected = e.Index == reportTabs.SelectedIndex;

        Color backColor = isSelected
            ? AppTheme.Green
            : Color.FromArgb(232, 243, 235);

        Color textColor = isSelected
            ? Color.White
            : AppTheme.GreenDark;

        using var backgroundBrush = new SolidBrush(backColor);
        using var textBrush = new SolidBrush(textColor);

        using var font = new Font(
            "Segoe UI",
            9.5f,
            FontStyle.Bold);

        Rectangle rect = e.Bounds;

        // Tạo khoảng cách nhỏ giữa các tab
        rect.Inflate(-2, -2);

        using var path = new GraphicsPath();

        int radius = 6;

        path.AddArc(rect.X, rect.Y, radius * 2, radius * 2, 180, 90);
        path.AddArc(rect.Right - radius * 2, rect.Y, radius * 2, radius * 2, 270, 90);
        path.AddArc(rect.Right - radius * 2, rect.Bottom - radius * 2,
            radius * 2, radius * 2, 0, 90);
        path.AddArc(rect.X, rect.Bottom - radius * 2,
            radius * 2, radius * 2, 90, 90);
        path.CloseFigure();

        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        e.Graphics.FillPath(backgroundBrush, path);

        TextRenderer.DrawText(
            e.Graphics,
            tab.Text,
            font,
            rect,
            textColor,
            TextFormatFlags.HorizontalCenter |
            TextFormatFlags.VerticalCenter |
            TextFormatFlags.EndEllipsis);
    }
    private void BuildReportTabs(TableLayoutPanel root)
    {
        reportTabs.Dock = DockStyle.Fill;
        reportTabs.Font = new Font("Segoe UI", 10, FontStyle.Bold);

        // Tùy chỉnh thanh chọn loại báo cáo
        reportTabs.DrawMode = TabDrawMode.OwnerDrawFixed;
        reportTabs.SizeMode = TabSizeMode.Fixed;
        reportTabs.ItemSize = new Size(175, 38);
        reportTabs.Padding = new Point(8, 5);

        reportTabs.DrawItem += ReportTabs_DrawItem;

        root.Controls.Add(reportTabs, 0, 3);

        var tabRevenue = new TabPage("Doanh thu theo ngày");
        var tabBestSelling = new TabPage("Sản phẩm bán chạy");
        var tabInventory = new TabPage("Tồn kho hiện tại");
        var tabExpiring = new TabPage("Hàng sắp hết hạn");
        var tabLowStock = new TabPage("Sản phẩm sắp hết");
        reportTabs.TabPages.Add(tabRevenue);
        reportTabs.TabPages.Add(tabBestSelling);
        reportTabs.TabPages.Add(tabInventory);
        reportTabs.TabPages.Add(tabExpiring);
        reportTabs.TabPages.Add(tabLowStock);
        reportTabs.SelectedIndexChanged += (_, _) =>
        {
            reportTabs.Invalidate();
        };
        SetupGrid(gridRevenue);
        SetupGrid(gridBestSelling);
        SetupGrid(gridInventory);
        SetupGrid(gridExpiringLots);
        SetupGrid(gridLowStock);

        BuildRevenueTab(tabRevenue);

        tabBestSelling.Controls.Add(gridBestSelling);
        tabInventory.Controls.Add(gridInventory);
        tabExpiring.Controls.Add(gridExpiringLots);
        tabLowStock.Controls.Add(gridLowStock);
    }

    private void BuildRevenueTab(TabPage tab)
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = Color.White
        };

        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 45));

        tab.Controls.Add(layout);

        revenueChart.Dock = DockStyle.Fill;
        revenueChart.BackColor = Color.White;
        revenueChart.Padding = new Padding(12);
        revenueChart.Paint += RevenueChart_Paint;

        layout.Controls.Add(revenueChart, 0, 0);
        layout.Controls.Add(gridRevenue, 0, 1);
    }

    private static void SetupGrid(DataGridView grid)
    {
        grid.Dock = DockStyle.Fill;
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AutoGenerateColumns = true;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.RowHeadersVisible = false;
        grid.BackgroundColor = Color.White;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

        AppTheme.StyleGrid(grid);
    }

    // =====================================================
    // KẾT NỐI VÀ TẢI DỮ LIỆU
    // =====================================================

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

    private void LoadReports()
    {
        if (dtFrom.Value.Date > dtTo.Value.Date)
        {
            MessageBox.Show(
                "Ngày bắt đầu không được lớn hơn ngày kết thúc.",
                "Khoảng thời gian không hợp lệ",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return;
        }

        try
        {
            using var connection = OpenConnection();

            LoadSummary(connection);
            LoadRevenueByDay(connection);
            LoadBestSelling(connection);
            LoadInventory(connection);
            LoadExpiringLots(connection);
            LoadLowStock(connection);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải báo cáo.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void LoadSummary(SqlConnection connection)
    {
        using var command = new SqlCommand(@"
        SELECT
            ISNULL(SUM(hd.tong_thanh_toan), 0) AS doanh_thu,
            COUNT(hd.ma_hoa_don) AS so_hoa_don,
            ISNULL((
                SELECT SUM(ct.so_luong)
                FROM dbo.CHI_TIET_HOA_DON ct
                INNER JOIN dbo.HOA_DON h
                    ON h.ma_hoa_don = ct.ma_hoa_don
                WHERE h.trang_thai = 'DaThanhToan'
                    AND h.ngay_lap >= @fromDate
                    AND h.ngay_lap < DATEADD(DAY, 1, @toDate)
            ), 0) AS so_san_pham
        FROM dbo.HOA_DON hd
        WHERE hd.trang_thai = 'DaThanhToan'
            AND hd.ngay_lap >= @fromDate
            AND hd.ngay_lap < DATEADD(DAY, 1, @toDate);",
            connection);

        AddDateParameters(command);

        using var reader = command.ExecuteReader();

        if (reader.Read())
        {
            totalRevenue = Convert.ToDecimal(reader["doanh_thu"]);
            totalInvoices = Convert.ToInt32(reader["so_hoa_don"]);
            totalQuantity = Convert.ToDecimal(reader["so_san_pham"]);

            lblRevenue.Text =
                totalRevenue.ToString("N0", ViCulture) + " ₫";

            lblInvoices.Text =
                totalInvoices.ToString("N0", ViCulture);

            // Số lượng sản phẩm bán ra hiển thị số nguyên
            lblQuantity.Text =
                totalQuantity.ToString("N0", ViCulture);
        }
    }

    private void LoadRevenueByDay(SqlConnection connection)
    {
        using var command = new SqlCommand(@"
        SELECT
            CAST(hd.ngay_lap AS DATE) AS [Ngày],
            COUNT(hd.ma_hoa_don) AS [Số hóa đơn],
            ISNULL(SUM(hd.tong_thanh_toan), 0) AS [Doanh thu (VNĐ)]
        FROM dbo.HOA_DON hd
        WHERE hd.trang_thai = 'DaThanhToan'
            AND hd.ngay_lap >= @fromDate
            AND hd.ngay_lap < DATEADD(DAY, 1, @toDate)
        GROUP BY CAST(hd.ngay_lap AS DATE)
        ORDER BY CAST(hd.ngay_lap AS DATE);",
            connection);

        AddDateParameters(command);

        var table = new DataTable();

        using var adapter = new SqlDataAdapter(command);
        adapter.Fill(table);

        // Lưu dữ liệu gốc để dùng cho biểu đồ và in báo cáo
        revenueData = table;

        // Tạo bảng hiển thị có thêm dòng tổng doanh thu
        var displayTable = new DataTable();

        displayTable.Columns.Add("Ngày", typeof(string));
        displayTable.Columns.Add("Số hóa đơn", typeof(int));
        displayTable.Columns.Add("Doanh thu (VNĐ)", typeof(decimal));

        decimal sumRevenue = 0;

        foreach (DataRow row in table.Rows)
        {
            DateTime date = Convert.ToDateTime(row["Ngày"]);
            int invoices = Convert.ToInt32(row["Số hóa đơn"]);
            decimal revenue = Convert.ToDecimal(row["Doanh thu (VNĐ)"]);

            sumRevenue += revenue;

            displayTable.Rows.Add(
                date.ToString("dd/MM/yyyy", ViCulture),
                invoices,
                revenue);
        }

        // Dòng tổng doanh thu cuối bảng
        if (table.Rows.Count > 0)
        {
            displayTable.Rows.Add(
                "TỔNG DOANH THU",
                DBNull.Value,
                sumRevenue);
        }

        gridRevenue.DataSource = displayTable;

        if (gridRevenue.Columns["Ngày"] != null)
        {
            gridRevenue.Columns["Ngày"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleCenter;
        }

        if (gridRevenue.Columns["Doanh thu (VNĐ)"] != null)
        {
            gridRevenue.Columns["Doanh thu (VNĐ)"].DefaultCellStyle.Format = "N0";

            gridRevenue.Columns["Doanh thu (VNĐ)"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }

        if (gridRevenue.Columns["Số hóa đơn"] != null)
        {
            gridRevenue.Columns["Số hóa đơn"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleCenter;
        }

        // Làm nổi bật dòng tổng doanh thu
        if (gridRevenue.Rows.Count > 0 && table.Rows.Count > 0)
        {
            DataGridViewRow totalRow =
                gridRevenue.Rows[gridRevenue.Rows.Count - 1];

            totalRow.DefaultCellStyle.BackColor =
                Color.FromArgb(232, 243, 235);

            totalRow.DefaultCellStyle.ForeColor =
                AppTheme.GreenDark;

            totalRow.DefaultCellStyle.Font =
                new Font(gridRevenue.Font, FontStyle.Bold);
        }

        revenueChart.Invalidate();
    }

    private void RevenueChart_Paint(object? sender, PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;

        int chartWidth = revenueChart.ClientSize.Width;
        int chartHeight = revenueChart.ClientSize.Height;

        if (chartWidth < 100 || chartHeight < 100)
            return;

        using var titleFont = new Font("Segoe UI", 11, FontStyle.Bold);
        using var labelFont = new Font("Segoe UI", 8);
        using var titleBrush = new SolidBrush(AppTheme.GreenDark);
        using var textBrush = new SolidBrush(AppTheme.Ink);
        using var gridPen = new Pen(Color.Gainsboro, 1);
        using var barBrush = new SolidBrush(AppTheme.Green);

        g.DrawString(
            "BIỂU ĐỒ DOANH THU THEO NGÀY",
            titleFont,
            titleBrush,
            12,
            8);

        if (revenueData.Rows.Count == 0)
        {
            using var emptyFont = new Font("Segoe UI", 10);

            const string message =
                "Không có dữ liệu doanh thu trong khoảng thời gian này.";

            SizeF textSize = g.MeasureString(message, emptyFont);

            g.DrawString(
                message,
                emptyFont,
                Brushes.Gray,
                (chartWidth - textSize.Width) / 2,
                chartHeight / 2);

            return;
        }

        int left = 75;
        int right = 20;
        int top = 45;
        int bottom = 45;

        int plotWidth = chartWidth - left - right;
        int plotHeight = chartHeight - top - bottom;

        if (plotWidth <= 0 || plotHeight <= 0)
            return;

        decimal maxRevenue = revenueData.AsEnumerable()
            .Max(row => row.Field<decimal>("Doanh thu (VNĐ)"));

        if (maxRevenue <= 0)
            maxRevenue = 1;

        decimal axisMax = Math.Ceiling(maxRevenue / 4m) * 4m;

        if (axisMax <= 0)
            axisMax = 1;

        for (int i = 0; i <= 4; i++)
        {
            int y = top + plotHeight - (plotHeight * i / 4);

            g.DrawLine(gridPen, left, y, chartWidth - right, y);

            decimal value = axisMax * i / 4m;
            string label = FormatCompactMoney(value);

            SizeF labelSize = g.MeasureString(label, labelFont);

            g.DrawString(
                label,
                labelFont,
                textBrush,
                left - labelSize.Width - 8,
                y - labelSize.Height / 2);
        }

        int count = revenueData.Rows.Count;
        float slotWidth = (float)plotWidth / count;
        float barWidth = Math.Max(2, Math.Min(35, slotWidth * 0.6f));

        int labelStep = Math.Max(1, (int)Math.Ceiling(count / 12.0));

        for (int i = 0; i < count; i++)
        {
            DataRow row = revenueData.Rows[i];

            decimal revenue =
                Convert.ToDecimal(row["Doanh thu (VNĐ)"]);

            float barHeight = (float)(revenue / axisMax * plotHeight);

            float x = left + i * slotWidth +
                      (slotWidth - barWidth) / 2;

            float y = top + plotHeight - barHeight;

            if (revenue > 0)
            {
                g.FillRectangle(
                    barBrush,
                    x,
                    y,
                    barWidth,
                    Math.Max(1, barHeight));
            }

            if (i % labelStep == 0 || i == count - 1)
            {
                DateTime date = Convert.ToDateTime(row["Ngày"]);

                string dateLabel = date.ToString("dd/MM", ViCulture);
                SizeF dateSize = g.MeasureString(dateLabel, labelFont);

                g.DrawString(
                    dateLabel,
                    labelFont,
                    textBrush,
                    x + barWidth / 2 - dateSize.Width / 2,
                    top + plotHeight + 7);
            }
        }
    }

    private static string FormatCompactMoney(decimal value)
    {
        if (value >= 1_000_000_000)
            return (value / 1_000_000_000m).ToString("0.#") + " tỷ";

        if (value >= 1_000_000)
            return (value / 1_000_000m).ToString("0.#") + " tr";

        if (value >= 1_000)
            return (value / 1_000m).ToString("0.#") + " k";

        return value.ToString("N0", ViCulture);
    }

    private void LoadBestSelling(SqlConnection connection)
    {
        using var command = new SqlCommand(@"
            WITH ProductSales AS
            (
                SELECT
                    sp.ma_san_pham,
                    sp.ten_san_pham,
                    SUM(ct.so_luong) AS so_luong_ban,
                    SUM(ct.thanh_tien) AS doanh_thu
                FROM dbo.CHI_TIET_HOA_DON ct
                INNER JOIN dbo.HOA_DON hd
                    ON hd.ma_hoa_don = ct.ma_hoa_don
                INNER JOIN dbo.SAN_PHAM sp
                    ON sp.ma_san_pham = ct.ma_san_pham
                WHERE hd.trang_thai = 'DaThanhToan'
                    AND hd.ngay_lap >= @fromDate
                    AND hd.ngay_lap < DATEADD(DAY, 1, @toDate)
                GROUP BY
                    sp.ma_san_pham,
                    sp.ten_san_pham
            ),
            RankedSales AS
            (
                SELECT
             ROW_NUMBER() OVER (
             ORDER BY
             doanh_thu DESC,
             so_luong_ban DESC,
             ma_san_pham ASC
             ) AS xep_hang,
                    ma_san_pham,
                    ten_san_pham,
                    so_luong_ban,
                    doanh_thu,
                    CAST(
                        doanh_thu * 100.0 /
                        NULLIF(SUM(doanh_thu) OVER (), 0)
                        AS DECIMAL(10, 2)
                    ) AS ty_trong
                FROM ProductSales
            )
            SELECT TOP 10
                xep_hang AS [Xếp hạng],
                ma_san_pham AS [Mã sản phẩm],
                ten_san_pham AS [Tên sản phẩm],
                so_luong_ban AS [Số lượng bán],
                doanh_thu AS [Doanh thu],
                ty_trong AS [Tỷ trọng doanh thu (%)]
            FROM RankedSales
            ORDER BY xep_hang;",
            connection);

        AddDateParameters(command);

        var table = new DataTable();

        using var adapter = new SqlDataAdapter(command);
        adapter.Fill(table);

        gridBestSelling.DataSource = table;

        if (gridBestSelling.Columns["Xếp hạng"] != null)
            gridBestSelling.Columns["Xếp hạng"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleCenter;

        if (gridBestSelling.Columns["Số lượng bán"] != null)
        {
            gridBestSelling.Columns["Số lượng bán"].DefaultCellStyle.Format = "N0";
            gridBestSelling.Columns["Số lượng bán"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }

        if (gridBestSelling.Columns["Doanh thu"] != null)
        {
            gridBestSelling.Columns["Doanh thu"].DefaultCellStyle.Format = "N0";
            gridBestSelling.Columns["Doanh thu"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }

        if (gridBestSelling.Columns["Tỷ trọng doanh thu (%)"] != null)
        {
            gridBestSelling.Columns["Tỷ trọng doanh thu (%)"].DefaultCellStyle.Format = "N2";
            gridBestSelling.Columns["Tỷ trọng doanh thu (%)"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }
    }

    private void LoadInventory(SqlConnection connection)
    {
        using var command = new SqlCommand(@"
            SELECT
                sp.ma_san_pham AS [Mã sản phẩm],
                sp.ten_san_pham AS [Tên sản phẩm],
                sp.don_vi_tinh AS [Đơn vị tính],
                ISNULL(SUM(lh.so_luong_con_lai), 0) AS [Tồn kho],
                CASE
                    WHEN sp.trang_thai = 'DangBan' THEN N'Đang bán'
                    WHEN sp.trang_thai = 'NgungBan' THEN N'Ngừng bán'
                    ELSE sp.trang_thai
                END AS [Trạng thái]
            FROM dbo.SAN_PHAM sp
            LEFT JOIN dbo.LO_HANG lh
                ON lh.ma_san_pham = sp.ma_san_pham
            GROUP BY
                sp.ma_san_pham,
                sp.ten_san_pham,
                sp.don_vi_tinh,
                sp.trang_thai
            ORDER BY sp.ten_san_pham;",
            connection);

        var table = new DataTable();

        using var adapter = new SqlDataAdapter(command);
        adapter.Fill(table);

        gridInventory.DataSource = table;

        if (gridInventory.Columns["Tồn kho"] != null)
        {
            gridInventory.Columns["Tồn kho"].DefaultCellStyle.Format = "N3";
            gridInventory.Columns["Tồn kho"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }
    }

    private void LoadExpiringLots(SqlConnection connection)
    {
        using var command = new SqlCommand(@"
            SELECT
                lh.ma_lo_hang AS [Mã lô],
                sp.ma_san_pham AS [Mã sản phẩm],
                sp.ten_san_pham AS [Tên sản phẩm],
                lh.han_su_dung AS [Hạn sử dụng],
                lh.so_luong_con_lai AS [Số lượng còn lại],
                DATEDIFF(
                    DAY,
                    CAST(GETDATE() AS DATE),
                    CAST(lh.han_su_dung AS DATE)
                ) AS [Số ngày còn lại],
                CASE
                    WHEN CAST(lh.han_su_dung AS DATE)
                         < CAST(GETDATE() AS DATE)
                        THEN N'Đã hết hạn'
                    WHEN CAST(lh.han_su_dung AS DATE)
                         = CAST(GETDATE() AS DATE)
                        THEN N'Hết hạn hôm nay'
                    ELSE N'Sắp hết hạn'
                END AS [Trạng thái],
                @warningDays AS [Ngưỡng cảnh báo]
            FROM dbo.LO_HANG lh
            INNER JOIN dbo.SAN_PHAM sp
                ON lh.ma_san_pham = sp.ma_san_pham
            WHERE
                lh.so_luong_con_lai > 0
                AND lh.han_su_dung IS NOT NULL
                AND DATEDIFF(
                    DAY,
                    CAST(GETDATE() AS DATE),
                    CAST(lh.han_su_dung AS DATE)
                    ) <= @warningDays
                ORDER BY lh.han_su_dung ASC;",
    connection);

        // Khai báo tham số ngưỡng cảnh báo hết hạn
        command.Parameters.Add(
            "@warningDays",
            SqlDbType.Int).Value = (int)numExpiryDays.Value;

        var table = new DataTable();

        using var adapter = new SqlDataAdapter(command);
        adapter.Fill(table);

        gridExpiringLots.DataSource = table;

        if (gridExpiringLots.Columns["Hạn sử dụng"] != null)
            gridExpiringLots.Columns["Hạn sử dụng"]
                .DefaultCellStyle.Format = "dd/MM/yyyy";

        if (gridExpiringLots.Columns["Số lượng còn lại"] != null)
        {
            gridExpiringLots.Columns["Số lượng còn lại"]
                .DefaultCellStyle.Format = "N3";

            gridExpiringLots.Columns["Số lượng còn lại"]
                .DefaultCellStyle.Alignment =
                    DataGridViewContentAlignment.MiddleRight;
        }

        if (gridExpiringLots.Columns["Số ngày còn lại"] != null)
            gridExpiringLots.Columns["Số ngày còn lại"]
                .DefaultCellStyle.Alignment =
                    DataGridViewContentAlignment.MiddleCenter;

        if (gridExpiringLots.Columns["Trạng thái"] != null)
            gridExpiringLots.Columns["Trạng thái"]
                .DefaultCellStyle.Alignment =
                    DataGridViewContentAlignment.MiddleCenter;
    }
    private void LoadLowStock(SqlConnection connection)
    {
        using var command = new SqlCommand(@"
        SELECT
            sp.ma_san_pham AS [Mã sản phẩm],
            sp.ten_san_pham AS [Tên sản phẩm],
            sp.don_vi_tinh AS [Đơn vị tính],
            ISNULL(SUM(lh.so_luong_con_lai), 0) AS [Tồn kho],
            @threshold AS [Ngưỡng cảnh báo]
        FROM dbo.SAN_PHAM sp
        LEFT JOIN dbo.LO_HANG lh
            ON lh.ma_san_pham = sp.ma_san_pham
        GROUP BY
            sp.ma_san_pham,
            sp.ten_san_pham,
            sp.don_vi_tinh
        HAVING
            ISNULL(SUM(lh.so_luong_con_lai), 0) <= @threshold
        ORDER BY
            ISNULL(SUM(lh.so_luong_con_lai), 0) ASC,
            sp.ten_san_pham ASC;",
            connection);

        command.Parameters.Add(
            "@threshold",
            SqlDbType.Decimal).Value = numLowStock.Value;

        var table = new DataTable();

        using var adapter = new SqlDataAdapter(command);
        adapter.Fill(table);

        gridLowStock.DataSource = table;

        if (gridLowStock.Columns["Tồn kho"] != null)
        {
            gridLowStock.Columns["Tồn kho"].DefaultCellStyle.Format = "N3";

            gridLowStock.Columns["Tồn kho"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }

        if (gridLowStock.Columns["Ngưỡng cảnh báo"] != null)
        {
            gridLowStock.Columns["Ngưỡng cảnh báo"].DefaultCellStyle.Format = "N0";

            gridLowStock.Columns["Ngưỡng cảnh báo"].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }
    }
    private void AddDateParameters(SqlCommand command)
    {
        command.Parameters.Add(
            "@fromDate", SqlDbType.DateTime2).Value =
            dtFrom.Value.Date;

        command.Parameters.Add(
            "@toDate", SqlDbType.DateTime2).Value =
            dtTo.Value.Date;
    }

    // =====================================================
    // CHUẨN BỊ DỮ LIỆU IN
    // =====================================================


    private bool PrepareReportForPrinting()
    {
        int selectedTab = reportTabs.SelectedIndex;

        if (selectedTab == 0 || selectedTab == 1)
        {
            if (dtFrom.Value.Date > dtTo.Value.Date)
            {
                MessageBox.Show(
                    "Ngày bắt đầu không được lớn hơn ngày kết thúc.",
                    "Khoảng thời gian không hợp lệ",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return false;
            }
        }

        DataTable? sourceTable;

        switch (selectedTab)
        {
            case 0:
                sourceTable = revenueData;
                printTitle = "BÁO CÁO DOANH THU";
                printIsRevenue = true;
                printNeedsSignature = true;
                break;

            case 1:
                sourceTable = gridBestSelling.DataSource as DataTable;
                printTitle = "BÁO CÁO SẢN PHẨM BÁN CHẠY";
                printIsRevenue = false;
                printNeedsSignature = true;
                break;

            case 2:
                sourceTable = gridInventory.DataSource as DataTable;
                printTitle = "BÁO CÁO TỒN KHO HIỆN TẠI";
                printIsRevenue = false;
                printNeedsSignature = true;
                break;

            case 3:
                sourceTable = gridExpiringLots.DataSource as DataTable;
                printTitle = "BÁO CÁO HÀNG SẮP HẾT HẠN";
                printIsRevenue = false;
                printNeedsSignature = true;
                break;
            case 4:
                sourceTable = gridLowStock.DataSource as DataTable;
                printTitle = "BÁO CÁO SẢN PHẨM SẮP HẾT";
                printIsRevenue = false;
                printNeedsSignature = true;
                break;
            default:
                MessageBox.Show(
                    "Vui lòng chọn một loại báo cáo.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return false;
        }

        if (sourceTable == null || sourceTable.Columns.Count == 0)
        {
            MessageBox.Show(
                "Chưa có dữ liệu báo cáo. Vui lòng nhấn Cập nhật trước.",
                "Chưa có dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            return false;
        }

        if (sourceTable.Rows.Count == 0)
        {
            MessageBox.Show(
                "Không có dữ liệu để in trong báo cáo này.",
                "Không có dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            return false;
        }

        // Sao chép dữ liệu để chuẩn bị in
        printData = sourceTable.Copy();

        // Thêm cột STT ở vị trí đầu tiên
        DataColumn sttColumn = new DataColumn("STT", typeof(int));
        printData.Columns.Add(sttColumn);
        sttColumn.SetOrdinal(0);

        for (int i = 0; i < printData.Rows.Count; i++)
        {
            printData.Rows[i]["STT"] = i + 1;
        }

        bool useLandscape =
            selectedTab == 1 || selectedTab == 3 || selectedTab == 4;
        printDocument.DefaultPageSettings.PaperSize =
            new PaperSize("A4", 827, 1169);

        printDocument.DefaultPageSettings.Landscape = useLandscape;

        printDocument.DefaultPageSettings.Margins =
            new Margins(40, 40, 45, 45);

        return true;
    }


    private void PreviewReport()
    {
        if (!PrepareReportForPrinting())
            return;

        try
        {
            printPreviewDialog.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể xem trước báo cáo.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void PrintReport()
    {
        if (!PrepareReportForPrinting())
            return;

        using var dialog = new PrintDialog
        {
            Document = printDocument,
            UseEXDialog = true
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            printDocument.Print();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể in báo cáo.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =====================================================
    // ĐỊNH DẠNG DỮ LIỆU IN
    // =====================================================

    private static bool IsNumericColumn(DataColumn column)
    {
        Type type = Nullable.GetUnderlyingType(column.DataType)
                    ?? column.DataType;

        return type == typeof(int)
            || type == typeof(long)
            || type == typeof(short)
            || type == typeof(decimal)
            || type == typeof(double)
            || type == typeof(float);
    }

    private static string FormatPrintValue(
    object value,
    DataColumn column)
    {
        if (value == DBNull.Value)
            return "";

        if (value is DateTime date)
            return date.ToString("dd/MM/yyyy", ViCulture);

        if (IsNumericColumn(column))
        {
            decimal number = Convert.ToDecimal(value);

            if (column.ColumnName.Contains("Tỷ trọng doanh thu"))
                return number.ToString("N2", ViCulture) + " %";

            // Số lượng sản phẩm đã bán: số nguyên
            if (column.ColumnName.Contains("Số lượng bán"))
                return number.ToString("N0", ViCulture);

            // Tồn kho và số lượng còn lại của lô: giữ 3 chữ số thập phân
            if (column.ColumnName.Contains("Số lượng")
                || column.ColumnName.Contains("Tồn kho"))
            {
                return number.ToString("N3", ViCulture);
            }

            return number.ToString("N0", ViCulture);
        }

        return Convert.ToString(value, ViCulture) ?? "";
    }
    // =====================================================
    // VẼ NỘI DUNG BÁO CÁO KHI IN / XUẤT PDF
    // =====================================================


    private void PrintDocument_PrintPage(
        object? sender,
        PrintPageEventArgs e)
    {
        Graphics g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;

        Rectangle bounds = e.MarginBounds;

        float x = bounds.Left;
        float y = bounds.Top;
        float width = bounds.Width;

        using var companyFont = new Font(
            "Times New Roman", 12, FontStyle.Bold);

        using var titleFont = new Font(
            "Times New Roman", 16, FontStyle.Bold);

        using var normalFont = new Font(
            "Times New Roman", 10, FontStyle.Regular);

        using var boldFont = new Font(
            "Times New Roman", 10, FontStyle.Bold);

        using var smallFont = new Font(
            "Times New Roman", 9, FontStyle.Regular);

        using var italicFont = new Font(
            "Times New Roman", 9, FontStyle.Italic);

        using var headerBrush = new SolidBrush(Color.Black);

        using var headerBackBrush =
            new SolidBrush(Color.FromArgb(232, 243, 235));

        using var totalBackBrush =
            new SolidBrush(Color.FromArgb(232, 243, 235));

        using var borderPen = new Pen(Color.Black, 0.7f);

        StringFormat center = new()
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center,
            Trimming = StringTrimming.EllipsisCharacter
        };

        StringFormat left = new()
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Center
        };

        StringFormat right = new()
        {
            Alignment = StringAlignment.Far,
            LineAlignment = StringAlignment.Center
        };

        // =================================================
        // TIÊU ĐỀ BÁO CÁO
        // =================================================

        if (printRowIndex == 0)
        {
            g.DrawString(
                "HƯNG LONG MINI MART",
                companyFont,
                headerBrush,
                new RectangleF(x, y, width, 22),
                center);

            y += 25;

            g.DrawString(
                printTitle,
                titleFont,
                headerBrush,
                new RectangleF(x, y, width, 30),
                center);

            y += 35;

            string periodText =
                printTitle.Contains("DOANH THU")
                || printTitle.Contains("BÁN CHẠY")
                    ? $"Từ ngày {dtFrom.Value:dd/MM/yyyy} đến ngày {dtTo.Value:dd/MM/yyyy}"
                    : $"Ngày lập báo cáo: {DateTime.Now:dd/MM/yyyy HH:mm}";

            g.DrawString(
                periodText,
                normalFont,
                headerBrush,
                new RectangleF(x, y, width, 20),
                center);

            y += 28;

            g.DrawLine(
                borderPen,
                x,
                y,
                x + width,
                y);

            y += 15;

            if (printIsRevenue)
            {
                g.DrawString(
                    $"Tổng doanh thu: {totalRevenue:N0} VNĐ",
                    boldFont,
                    headerBrush,
                    new RectangleF(x, y, width, 20),
                    left);

                y += 20;

                g.DrawString(
                    $"Số hóa đơn: {totalInvoices:N0}",
                    normalFont,
                    headerBrush,
                    new RectangleF(x, y, width, 20),
                    left);

                y += 20;

                g.DrawString(
                    $"Số lượng sản phẩm đã bán: {totalQuantity:N0}",
                    normalFont,
                    headerBrush,
                    new RectangleF(x, y, width, 20),
                    left);

                y += 20;
            }
        }

        // =================================================
        // KIỂM TRA DỮ LIỆU
        // =================================================

        if (printData == null || printData.Columns.Count == 0)
        {
            e.HasMorePages = false;
            return;
        }

        int columnCount = printData.Columns.Count;

        // Tỷ lệ chiều rộng cột, đã tính cả cột STT
        float[] weights = printTitle switch
        {
            "BÁO CÁO DOANH THU" =>
                new float[]
                {
                0.10f, 0.30f, 0.20f, 0.40f
                },

            "BÁO CÁO SẢN PHẨM BÁN CHẠY" =>
                new float[]
                {
                0.06f, 0.08f, 0.15f, 0.25f,
                0.11f, 0.20f, 0.15f
                },

            "BÁO CÁO TỒN KHO HIỆN TẠI" =>
                new float[]
                {
                0.08f, 0.13f, 0.28f,
                0.13f, 0.15f, 0.23f
                },

            "BÁO CÁO HÀNG SẮP HẾT HẠN" =>
                new float[]
                {
                0.06f, 0.08f, 0.09f,
                0.20f, 0.11f, 0.12f,
                0.09f, 0.15f, 0.10f
                },
            "BÁO CÁO SẢN PHẨM SẮP HẾT" =>
                new float[]
                {
                 0.08f, 0.14f, 0.30f,
                 0.14f, 0.17f, 0.17f
                },
            _ => Enumerable.Repeat(
                1f / columnCount,
                columnCount).ToArray()
        };

        if (weights.Length != columnCount)
        {
            weights = Enumerable.Repeat(
                1f / columnCount,
                columnCount).ToArray();
        }

        float[] columnWidths = new float[columnCount];

        for (int i = 0; i < columnCount; i++)
        {
            columnWidths[i] = width * weights[i];
        }

        const float headerHeight = 38f;
        const float rowHeight = 30f;

        // Chừa không gian cho tổng doanh thu và chữ ký
        const float revenueFinalBlockHeight = 175f;

        // =================================================
        // VẼ TIÊU ĐỀ CỘT
        // =================================================

        float currentX = x;

        for (int i = 0; i < columnCount; i++)
        {
            RectangleF cell = new RectangleF(
                currentX,
                y,
                columnWidths[i],
                headerHeight);

            g.FillRectangle(headerBackBrush, cell);

            g.DrawRectangle(
                borderPen,
                cell.X,
                cell.Y,
                cell.Width,
                cell.Height);

            g.DrawString(
                printData.Columns[i].ColumnName,
                boldFont,
                headerBrush,
                new RectangleF(
                    cell.X + 3,
                    cell.Y + 2,
                    cell.Width - 6,
                    cell.Height - 4),
                center);

            currentX += columnWidths[i];
        }

        y += headerHeight;

        // =================================================
        // VẼ CÁC DÒNG DỮ LIỆU
        // =================================================
        bool needSignature = printNeedsSignature;
        while (printRowIndex < printData.Rows.Count)
        {
            bool isLastRow =
                printRowIndex == printData.Rows.Count - 1;

            float rowBottomLimit = bounds.Bottom - 35;

            if (isLastRow)
            {
                if (printIsRevenue)
                {
                    rowBottomLimit -= revenueFinalBlockHeight;
                }
                else if (needSignature)
                {
                    rowBottomLimit -= 110;
                }
            }

            if (y + rowHeight > rowBottomLimit)
            {
                break;
            }

            DataRow row = printData.Rows[printRowIndex];

            currentX = x;

            for (int i = 0; i < columnCount; i++)
            {
                RectangleF cell = new RectangleF(
                    currentX,
                    y,
                    columnWidths[i],
                    rowHeight);

                g.DrawRectangle(
                    borderPen,
                    cell.X,
                    cell.Y,
                    cell.Width,
                    cell.Height);

                string value = FormatPrintValue(
                    row[i],
                    printData.Columns[i]);

                // Toàn bộ dữ liệu trong bảng căn giữa
                g.DrawString(
                    value,
                    normalFont,
                    headerBrush,
                    new RectangleF(
                        cell.X + 3,
                        cell.Y + 2,
                        cell.Width - 6,
                        cell.Height - 4),
                    center);

                currentX += columnWidths[i];
            }

            y += rowHeight;
            printRowIndex++;
        }


        // =================================================
        // TỔNG DOANH THU VÀ CHỮ KÝ QUẢN LÝ
        // =================================================

        bool allRowsPrinted =
            printRowIndex >= printData.Rows.Count;



        if (allRowsPrinted && needSignature)
        {
            // Chỉ báo cáo doanh thu mới có dòng tổng doanh thu
            if (printIsRevenue)
            {
                decimal sumRevenue = 0;

                foreach (DataRow row in printData.Rows)
                {
                    sumRevenue += Convert.ToDecimal(
                        row["Doanh thu (VNĐ)"]);
                }

                y += 5;

                float totalRowHeight = 30f;
                float firstColumnsWidth = 0;

                for (int i = 0; i < columnCount - 1; i++)
                {
                    firstColumnsWidth += columnWidths[i];
                }

                RectangleF totalLabelCell = new RectangleF(
                    x, y, firstColumnsWidth, totalRowHeight);

                RectangleF totalValueCell = new RectangleF(
                    x + firstColumnsWidth,
                    y,
                    columnWidths[columnCount - 1],
                    totalRowHeight);

                g.FillRectangle(totalBackBrush, totalLabelCell);
                g.FillRectangle(totalBackBrush, totalValueCell);

                g.DrawRectangle(borderPen,
                    totalLabelCell.X, totalLabelCell.Y,
                    totalLabelCell.Width, totalLabelCell.Height);

                g.DrawRectangle(borderPen,
                    totalValueCell.X, totalValueCell.Y,
                    totalValueCell.Width, totalValueCell.Height);

                g.DrawString(
                    "TỔNG DOANH THU",
                    boldFont,
                    headerBrush,
                    totalLabelCell,
                    center);

                g.DrawString(
                    sumRevenue.ToString("N0", ViCulture) + " VNĐ",
                    boldFont,
                    headerBrush,
                    totalValueCell,
                    center);

                y += totalRowHeight + 15;
            }
            else
            {
                y += 25;
            }

            // Chữ ký quản lý căn bên phải
            float signatureWidth = width * 0.45f;
            float signatureX = x + width - signatureWidth;

            g.DrawString(
                "NGƯỜI LẬP BÁO CÁO",
                boldFont,
                headerBrush,
                new RectangleF(
                    signatureX,
                    y,
                    signatureWidth,
                    20),
                center);

            y += 20;

            g.DrawString(
                "(Ký, ghi rõ họ tên)",
                italicFont,
                headerBrush,
                new RectangleF(
                    signatureX,
                    y,
                    signatureWidth,
                    18),
                center);

            // Khoảng trống để ký
            y += 55;

            g.DrawLine(
                borderPen,
                signatureX + signatureWidth / 2 - 65,
                y,
                signatureX + signatureWidth / 2 + 65,
                y);
        }

        // =================================================
        // CHÂN TRANG
        // =================================================

        printPageNumber++;

        g.DrawLine(
            borderPen,
            bounds.Left,
            bounds.Bottom - 25,
            bounds.Right,
            bounds.Bottom - 25);

        g.DrawString(
            $"Hưng Long Mini Mart | Ngày in: {DateTime.Now:dd/MM/yyyy HH:mm}",
            smallFont,
            headerBrush,
            new RectangleF(
                bounds.Left,
                bounds.Bottom - 22,
                width * 0.75f,
                18),
            left);

        g.DrawString(
            $"Trang {printPageNumber}",
            smallFont,
            headerBrush,
            new RectangleF(
                bounds.Left + width * 0.75f,
                bounds.Bottom - 22,
                width * 0.25f,
                18),
            right);

        e.HasMorePages =
            printRowIndex < printData.Rows.Count;
    }
}