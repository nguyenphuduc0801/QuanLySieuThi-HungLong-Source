using Microsoft.Data.SqlClient;
using System.Data;
using System.Globalization;
using System.Drawing.Drawing2D;

namespace QuanLySieuThi;

public class FrmMain : Form
{
    private readonly Panel sidebar = new();
    private readonly Panel content = new();
    private readonly Label lblTitle = new();
    private readonly Label lblBreadcrumb = new();
    private readonly Label lblClock = new();
    private readonly Label lblUser = new();

    private AuthenticatedUser? currentUser;
    private readonly Dictionary<string, Button> navButtons = new();
    private Button? activeButton;
    private Panel _workspace = new();

    public FrmMain(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "Hưng Long Mini Mart | Hệ thống quản lý";
        WindowState = FormWindowState.Maximized;
        MinimumSize = new Size(1000, 650);
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        StartPosition = FormStartPosition.CenterScreen;

        BuildLayout();
        BuildSidebar();
        BuildWorkspace();
        ShowDashboard();
    }

    private bool HasPermission(string function)
    {
        string role = currentUser?.TenVaiTro ?? "";

        if (role == "QuanTriVien")
            return true;

        if (role == "NhanVienBanHang")
        {
            return function == "Tổng quan"
                || function == "Bán hàng (POS)"
                || function == "Hóa đơn"
                || function == "Sản phẩm"
                || function == "Danh mục sản phẩm"
                || function == "Khách hàng";
        }

        if (role == "NhanVienKho")
        {
            return function == "Tổng quan"
                || function == "Sản phẩm"
                || function == "Danh mục sản phẩm"
                || function == "Nhà cung cấp"
                || function == "Nhập hàng"
                || function == "Lô hàng"
                || function == "Kiểm kê kho"
                || function == "Hàng lỗi"
                || function == "Điều chỉnh kho";
        }

        return false;
    }

    private void BuildLayout()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = AppTheme.Canvas
        };

        root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 252));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(root);

        sidebar.Dock = DockStyle.Fill;
        root.Controls.Add(sidebar, 0, 0);

        var workspace = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas,
            Margin = Padding.Empty
        };

        root.Controls.Add(workspace, 1, 0);
        workspace.Tag = "workspace";
        _workspace = workspace;
    }



    private void BuildSidebar()
    {
        sidebar.BackColor = AppTheme.GreenDark;
        sidebar.Padding = Padding.Empty;

        // 1. MENU: thêm trước để tránh che khu vực logo và chân trang
        var nav = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoScroll = true,
            BackColor = AppTheme.GreenDark,
            Padding = new Padding(12, 12, 12, 16)
        };

        sidebar.Controls.Add(nav);

        // 2. KHU VỰC LOGO
        var brand = new Panel
        {
            Dock = DockStyle.Top,
            Height = 112,
            BackColor = Color.FromArgb(10, 160, 52),
            Padding = new Padding(10, 8, 10, 8)
        };

        string logoPath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "Assets",
            "hunglong.png"
        );

        var logo = new PictureBox
        {
            Dock = DockStyle.Fill,
            SizeMode = PictureBoxSizeMode.Zoom,
            BackColor = Color.FromArgb(10, 160, 52)
        };

        using (var image = Image.FromFile(logoPath))
        {
            logo.Image = new Bitmap(image);
        }

        brand.Controls.Add(logo);
        sidebar.Controls.Add(brand);

        // 3. CHÂN SIDEBAR
        var footer = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 62,
            BackColor = AppTheme.GreenDark,
            Padding = new Padding(16, 7, 12, 6)
        };

        footer.Controls.Add(new Label
        {
            Text = "●  Hệ thống đang hoạt động",
            Dock = DockStyle.Top,
            ForeColor = Color.FromArgb(205, 225, 210),
            Font = AppTheme.Small,
            Height = 22
        });

        sidebar.Controls.Add(footer);

        // 4. CÁC NHÓM MENU
        AddGroup(nav, "KHÔNG GIAN LÀM VIỆC",
            ("▦   Tổng quan", "Tổng quan", ShowDashboard));

        AddGroup(nav, "BÁN HÀNG",
            ("▣   Bán hàng (POS)", "Bán hàng (POS)", () => OpenModule("Bán hàng (POS)")),
            ("▤   Hóa đơn", "Hóa đơn", () => OpenModule("Hóa đơn")));

        AddGroup(nav, "HÀNG HÓA && ĐỐI TÁC",
            ("▧   Sản phẩm", "Sản phẩm", () => OpenModule("Sản phẩm")),
            ("▤   Danh mục sản phẩm", "Danh mục sản phẩm", () => OpenModule("Danh mục sản phẩm")),
            ("♧   Nhà cung cấp", "Nhà cung cấp", () => OpenModule("Nhà cung cấp")),
            ("♙  Khách hàng", "Khách hàng", () => OpenModule("Khách hàng")));

        AddGroup(nav, "KHO HÀNG",
            ("⇩   Nhập hàng", "Nhập hàng", () => OpenModule("Nhập hàng")),
            ("▥   Lô hàng && hạn sử dụng", "Lô hàng", () => OpenModule("Lô hàng")),
            ("▦   Kiểm kê kho", "Kiểm kê kho", () => OpenModule("Kiểm kê kho")),
            ("!   Hàng lỗi && trả hàng", "Hàng lỗi", () => OpenModule("Hàng lỗi")),
            ("⇧   Điều chỉnh kho", "Điều chỉnh kho", () => OpenModule("Điều chỉnh kho")));

        AddGroup(nav, "QUẢN TRỊ",
            ("▥   Báo cáo thống kê", "Báo cáo thống kê", () => OpenModule("Báo cáo thống kê")),
            ("♙  Nhân viên && tài khoản", "Nhân viên && tài khoản",
                () => OpenModule("Nhân viên && tài khoản")));
    }



    private void AddGroup(
        FlowLayoutPanel nav,
        string heading,
        params (string caption, string key, Action action)[] items)
    {
        var allowedItems = items.Where(item => HasPermission(item.key)).ToArray();
        if (allowedItems.Length == 0)
            return;

        nav.Controls.Add(new Label
        {
            Text = heading,
            Width = 220,
            Height = 29,
            ForeColor = AppTheme.Yellow,
            Font = new Font("Segoe UI", 8F, FontStyle.Bold),
            Padding = new Padding(7, 10, 0, 0),
            Margin = new Padding(0, 5, 0, 1)
        });

        foreach (var item in allowedItems)
        {
            var button = new Button
            {
                Text = item.caption,
                Tag = item.key,
                Width = 220,
                Height = 39,
                TextAlign = ContentAlignment.MiddleLeft,
                FlatStyle = FlatStyle.Flat,
                BackColor = AppTheme.GreenDark,
                ForeColor = Color.FromArgb(239, 247, 241),
                Font = AppTheme.Body,
                Cursor = Cursors.Hand,
                Padding = new Padding(8, 0, 0, 0),
                Margin = new Padding(0, 2, 0, 2),
                UseVisualStyleBackColor = false
            };

            button.FlatAppearance.BorderSize = 0;
            button.FlatAppearance.MouseOverBackColor = AppTheme.Green;
            button.Click += (_, _) =>
            {
                SetActive(button);
                item.action();
            };

            navButtons[item.key] = button;
            nav.Controls.Add(button);
        }
    }

    private void BuildWorkspace()
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            BackColor = AppTheme.Canvas
        };

        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 78));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        _workspace.Controls.Add(layout);

        var top = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Padding = new Padding(28, 10, 0, 8),
            Margin = Padding.Empty
        };

        // Dòng điều hướng
        lblBreadcrumb.AutoSize = true;
        lblBreadcrumb.Font = AppTheme.Small;
        lblBreadcrumb.ForeColor = AppTheme.Muted;
        lblBreadcrumb.Location = new Point(0, 3);

        // Tiêu đề chức năng
        lblTitle.Text = "Tổng quan";
        lblTitle.AutoSize = true;
        lblTitle.Font = AppTheme.Heading;
        lblTitle.ForeColor = AppTheme.GreenDark;
        lblTitle.Location = new Point(0, 27);

        lblClock.Visible = false;

        lblUser.Text = currentUser?.HoTen ?? "Chưa xác định tài khoản";
        lblUser.AutoSize = true;
        lblUser.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
        lblUser.ForeColor = AppTheme.GreenDark;

        var lblRole = new Label
        {
            Text = currentUser?.TenVaiTro switch
            {
                "QuanTriVien" => "Quản trị viên",
                "NhanVienBanHang" => "Nhân viên bán hàng",
                "NhanVienKho" => "Nhân viên kho",
                _ => "Người dùng"
            },
            AutoSize = true,
            Font = new Font("Segoe UI", 8.5F),
            ForeColor = AppTheme.Muted
        };

        top.Controls.AddRange(new Control[] { lblTitle, lblBreadcrumb, lblUser, lblRole });

        top.Resize += (_, _) =>
        {
            lblUser.Location = new Point(top.ClientSize.Width - lblUser.Width - 28, 13);
            lblRole.Location = new Point(top.ClientSize.Width - lblRole.Width - 28, 39);
        };
        top.PerformLayout();

        layout.Controls.Add(top, 0, 0);

        content.Dock = DockStyle.Fill;
        content.Padding = new Padding(24, 20, 24, 20);
        content.BackColor = AppTheme.Canvas;
        content.Margin = Padding.Empty;
        layout.Controls.Add(content, 0, 1);
    }

    private void SetActive(Button button)
    {
        if (activeButton != null)
        {
            activeButton.BackColor = AppTheme.GreenDark;
            activeButton.ForeColor = Color.FromArgb(239, 247, 241);
        }

        activeButton = button;
        activeButton.BackColor = AppTheme.Green;
        activeButton.ForeColor = Color.White;
    }

    private void SetPage(string title)
    {
        lblTitle.Text = title;
        lblBreadcrumb.Text = "TRANG CHỦ  /  " + title.ToUpperInvariant();
    }

    private void ShowDashboard()
    {
        SetPage("Tổng quan");
        content.Controls.Clear();

        decimal doanhThu = 0;
        int soHoaDon = 0;
        int soSanPhamHetHang = 0;
        int soLoCanHan = 0;

        var doanhThu7Ngay = new List<RevenuePoint>();
        var topSanPham = new List<(string TenSanPham, decimal SoLuongBan)>();
        var canhBaoTonKho = new List<(string TenSanPham, decimal SoLuongTon)>();

        bool ketNoiThanhCong = false;
        string thongBao = "Dữ liệu được cập nhật từ cơ sở dữ liệu.";

        try
        {
            using var connection = Database.GetConnection();
            if (connection.State != ConnectionState.Open)
                connection.Open();

            using (var command = new SqlCommand(@"
                DECLARE @HomNay DATE = CAST(GETDATE() AS DATE);

                SELECT
                    ISNULL((
                        SELECT SUM(hd.tong_thanh_toan)
                        FROM dbo.HOA_DON hd
                        WHERE hd.trang_thai = 'DaThanhToan'
                          AND hd.ngay_lap >= @HomNay
                          AND hd.ngay_lap < DATEADD(DAY, 1, @HomNay)
                    ), 0) AS doanh_thu,
                    (
                        SELECT COUNT(*)
                        FROM dbo.HOA_DON hd
                        WHERE hd.trang_thai = 'DaThanhToan'
                          AND hd.ngay_lap >= @HomNay
                          AND hd.ngay_lap < DATEADD(DAY, 1, @HomNay)
                    ) AS so_hoa_don,
                    (
                        SELECT COUNT(*)
                        FROM dbo.SAN_PHAM sp
                        WHERE sp.trang_thai = 'DangBan'
                          AND NOT EXISTS (
                              SELECT 1
                              FROM dbo.LO_HANG lh
                              WHERE lh.ma_san_pham = sp.ma_san_pham
                                AND lh.so_luong_con_lai > 0
                          )
                    ) AS so_san_pham_het_hang,
                    (
                        SELECT COUNT(*)
                        FROM dbo.LO_HANG lh
                        WHERE lh.so_luong_con_lai > 0
                          AND lh.han_su_dung >= @HomNay
                          AND lh.han_su_dung <= DATEADD(DAY, 30, @HomNay)
                    ) AS so_lo_can_han;", connection))
            using (var reader = command.ExecuteReader())
            {
                if (reader.Read())
                {
                    doanhThu = Convert.ToDecimal(reader["doanh_thu"]);
                    soHoaDon = Convert.ToInt32(reader["so_hoa_don"]);
                    soSanPhamHetHang = Convert.ToInt32(reader["so_san_pham_het_hang"]);
                    soLoCanHan = Convert.ToInt32(reader["so_lo_can_han"]);
                }
            }

            var duLieuTheoNgay = new Dictionary<DateTime, decimal>();

            using (var commandChart = new SqlCommand(@"
                SELECT CAST(ngay_lap AS DATE) AS ngay,
                       SUM(tong_thanh_toan) AS doanh_thu
                FROM dbo.HOA_DON
                WHERE trang_thai = 'DaThanhToan'
                  AND ngay_lap >= DATEADD(DAY, -6, CAST(GETDATE() AS DATE))
                  AND ngay_lap < DATEADD(DAY, 1, CAST(GETDATE() AS DATE))
                GROUP BY CAST(ngay_lap AS DATE)
                ORDER BY ngay;", connection))
            using (var chartReader = commandChart.ExecuteReader())
            {
                while (chartReader.Read())
                {
                    DateTime ngay = Convert.ToDateTime(chartReader["ngay"]).Date;
                    duLieuTheoNgay[ngay] = Convert.ToDecimal(chartReader["doanh_thu"]);
                }
            }

            DateTime homNay = DateTime.Today;
            for (int i = 6; i >= 0; i--)
            {
                DateTime ngay = homNay.AddDays(-i);
                doanhThu7Ngay.Add(new RevenuePoint
                {
                    Date = ngay,
                    Revenue = duLieuTheoNgay.TryGetValue(ngay, out decimal tien) ? tien : 0
                });
            }

            using (var commandTop = new SqlCommand(@"
                SELECT TOP 5
                    sp.ten_san_pham,
                    SUM(ct.so_luong) AS so_luong_ban
                FROM dbo.CHI_TIET_HOA_DON ct
                INNER JOIN dbo.HOA_DON hd ON hd.ma_hoa_don = ct.ma_hoa_don
                INNER JOIN dbo.SAN_PHAM sp ON sp.ma_san_pham = ct.ma_san_pham
                WHERE hd.trang_thai = 'DaThanhToan'
                  AND hd.ngay_lap >= DATEADD(DAY, -6, CAST(GETDATE() AS DATE))
                  AND hd.ngay_lap < DATEADD(DAY, 1, CAST(GETDATE() AS DATE))
                GROUP BY sp.ten_san_pham
                ORDER BY SUM(ct.so_luong) DESC;", connection))
            using (var topReader = commandTop.ExecuteReader())
            {
                while (topReader.Read())
                {
                    topSanPham.Add((
                        Convert.ToString(topReader["ten_san_pham"]) ?? "",
                        Convert.ToDecimal(topReader["so_luong_ban"])
                    ));
                }
            }

            using (var commandStock = new SqlCommand(@"
                SELECT
                    sp.ten_san_pham,
                    ISNULL(SUM(lh.so_luong_con_lai), 0) AS so_luong_ton
                FROM dbo.SAN_PHAM sp
                LEFT JOIN dbo.LO_HANG lh
                    ON lh.ma_san_pham = sp.ma_san_pham
                   AND lh.so_luong_con_lai > 0
                WHERE sp.trang_thai = 'DangBan'
                GROUP BY sp.ma_san_pham, sp.ten_san_pham
                HAVING ISNULL(SUM(lh.so_luong_con_lai), 0)
                 <= MAX(sp.ton_kho_toi_thieu)
                ORDER BY so_luong_ton ASC, sp.ten_san_pham;", connection))
            using (var stockReader = commandStock.ExecuteReader())
            {
                while (stockReader.Read())
                {
                    canhBaoTonKho.Add((
                        Convert.ToString(stockReader["ten_san_pham"]) ?? "",
                        Convert.ToDecimal(stockReader["so_luong_ton"])
                    ));
                }
            }

            ketNoiThanhCong = true;
        }
        catch (Exception ex)
        {
            thongBao = "Không thể tải dữ liệu từ SQL Server: " + ex.Message;
        }

        string dinhDangTien = doanhThu.ToString(
            "N0", CultureInfo.GetCultureInfo("vi-VN")) + " ₫";

        var page = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            BackColor = AppTheme.Canvas,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };

        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 135));
        page.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
        page.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
        content.Controls.Add(page);

        var welcome = new Panel { Dock = DockStyle.Fill };
        welcome.Controls.Add(new Label
        {
            Text = $"Xin chào, {currentUser?.HoTen ?? "bạn"}!",
            AutoSize = true,
            Font = new Font("Segoe UI", 16, FontStyle.Bold),
            ForeColor = AppTheme.Ink,
            Location = new Point(0, 0)
        });
        page.Controls.Add(welcome, 0, 0);

        var metrics = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 1,
            BackColor = AppTheme.Canvas,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };

        for (int i = 0; i < 4; i++)
            metrics.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));

        if (ketNoiThanhCong)
        {
            AddMetric(metrics, 0, "DOANH THU HÔM NAY", dinhDangTien,
                "Tổng tiền hóa đơn đã thanh toán", "₫");
            AddMetric(metrics, 1, "HÓA ĐƠN HÔM NAY", soHoaDon.ToString("N0"),
                "Số hóa đơn đã thanh toán", "▤");
            AddMetric(metrics, 2, "SẢN PHẨM HẾT HÀNG", soSanPhamHetHang.ToString("N0"),
                "Sản phẩm đang bán không còn tồn", "!");
            AddMetric(metrics, 3, "LÔ HÀNG CẬN HẠN", soLoCanHan.ToString("N0"),
                "Lô còn hàng, HSD trong 30 ngày", "◷");
        }
        else
        {
            AddMetric(metrics, 0, "DOANH THU HÔM NAY", "—", "Không tải được dữ liệu", "₫");
            AddMetric(metrics, 1, "HÓA ĐƠN HÔM NAY", "—", "Không tải được dữ liệu", "▤");
            AddMetric(metrics, 2, "SẢN PHẨM HẾT HÀNG", "—", "Không tải được dữ liệu", "!");
            AddMetric(metrics, 3, "LÔ HÀNG CẬN HẠN", "—", "Không tải được dữ liệu", "◷");
        }

        page.Controls.Add(metrics, 0, 1);

        var charts = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = AppTheme.Canvas,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };
        charts.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        charts.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

        var revenueChart = CreateRevenueChart(doanhThu7Ngay);
        revenueChart.Margin = new Padding(0, 0, 8, 0);

        var topChart = CreateTopProductChart(topSanPham);
        topChart.Margin = new Padding(8, 0, 0, 0);

        charts.Controls.Add(revenueChart, 0, 0);
        charts.Controls.Add(topChart, 1, 0);
        page.Controls.Add(charts, 0, 2);

        var stockPanel = CreateWhitePanel();
        stockPanel.Margin = Padding.Empty;
        stockPanel.Padding = new Padding(16);

        var stockTitle = new Label
        {
            Text = "CẢNH BÁO TỒN KHO",
            Dock = DockStyle.Top,
            Height = 30,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark,
            TextAlign = ContentAlignment.MiddleLeft
        };
        stockPanel.Controls.Add(stockTitle);

        var stockGrid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            RowHeadersVisible = false,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.None,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            Font = AppTheme.Body,
            ColumnHeadersHeight = 32,
            RowTemplate = { Height = 28 },
            EnableHeadersVisualStyles = false
        };

        stockGrid.ColumnHeadersDefaultCellStyle.BackColor = AppTheme.GreenLight;
        stockGrid.ColumnHeadersDefaultCellStyle.ForeColor = AppTheme.GreenDark;
        stockGrid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.5F, FontStyle.Bold);
        stockGrid.DefaultCellStyle.SelectionBackColor = AppTheme.GreenLight;
        stockGrid.DefaultCellStyle.SelectionForeColor = AppTheme.GreenDark;
        stockGrid.Columns.Add("TenSanPham", "Tên sản phẩm");
        stockGrid.Columns.Add("SoLuongTon", "Số lượng tồn");
        stockGrid.Columns.Add("TrangThai", "Tình trạng");

        foreach (var item in canhBaoTonKho)
        {
            int index = stockGrid.Rows.Add(
                item.TenSanPham,
                item.SoLuongTon.ToString("N0"),
                item.SoLuongTon == 0 ? "Hết hàng" : "Sắp hết hàng");

            stockGrid.Rows[index].DefaultCellStyle.ForeColor =
                item.SoLuongTon == 0 ? Color.Firebrick : Color.DarkOrange;
        }

        if (canhBaoTonKho.Count == 0)
            stockGrid.Rows.Add("Không có sản phẩm cần cảnh báo", "", "");

        stockPanel.Controls.Add(stockGrid);
        stockGrid.BringToFront();
        page.Controls.Add(stockPanel, 0, 3);

        if (!ketNoiThanhCong)
        {
            var errorLabel = new Label
            {
                Text = thongBao,
                AutoSize = false,
                Dock = DockStyle.Bottom,
                Height = 24,
                ForeColor = Color.Firebrick,
                Font = AppTheme.Small
            };
            stockPanel.Controls.Add(errorLabel);
            errorLabel.BringToFront();
        }

        if (navButtons.TryGetValue("Tổng quan", out var home))
            SetActive(home);
    }

    private class RevenuePoint
    {
        public DateTime Date { get; set; }
        public decimal Revenue { get; set; }
    }

    private Panel CreateRevenueChart(List<RevenuePoint> data)
    {
        var chart = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Margin = Padding.Empty
        };

        chart.Paint += (_, e) =>
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            int left = 55;
            int right = chart.Width - 18;
            int top = 48;
            int bottom = chart.Height - 42;
            if (right <= left || bottom <= top) return;

            decimal max = Math.Max(data.Count > 0 ? data.Max(x => x.Revenue) : 0, 10000);
            max = Math.Ceiling(max / 10000) * 10000;

            using var gridPen = new Pen(Color.FromArgb(230, 235, 230));
            using var barBrush = new SolidBrush(AppTheme.Green);
            using var textBrush = new SolidBrush(AppTheme.Muted);
            using var titleBrush = new SolidBrush(AppTheme.GreenDark);
            using var titleFont = new Font("Segoe UI", 9, FontStyle.Bold);
            using var labelFont = new Font("Segoe UI", 8);

            g.DrawString("DOANH THU 7 NGÀY GẦN NHẤT", titleFont, titleBrush, 16, 14);

            for (int i = 0; i <= 4; i++)
            {
                float y = bottom - (bottom - top) * i / 4f;
                g.DrawLine(gridPen, left, y, right, y);
                decimal value = max * i / 4;
                g.DrawString((value / 1000).ToString("N0") + "k",
                    labelFont, textBrush, 5, y - 8);
            }

            int count = Math.Min(data.Count, 7);
            float slot = (right - left) / 7f;
            float barWidth = Math.Min(35, slot * 0.55f);

            for (int i = 0; i < count; i++)
            {
                float height = (float)(data[i].Revenue / max) * (bottom - top);
                float x = left + slot * i + (slot - barWidth) / 2;
                float y = bottom - height;

                if (height > 0)
                    g.FillRectangle(barBrush, x, y, barWidth, height);

                string day = data[i].Date.ToString("dd/MM");
                SizeF size = g.MeasureString(day, labelFont);
                g.DrawString(day, labelFont, textBrush,
                    x + barWidth / 2 - size.Width / 2, bottom + 8);
            }
        };

        return chart;
    }

    private Panel CreateTopProductChart(List<(string TenSanPham, decimal SoLuongBan)> data)
    {
        var chart = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Margin = Padding.Empty
        };

        chart.Paint += (_, e) =>
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            using var titleBrush = new SolidBrush(AppTheme.GreenDark);
            using var textBrush = new SolidBrush(AppTheme.Muted);
            using var barBrush = new SolidBrush(AppTheme.Green);
            using var trackBrush = new SolidBrush(Color.FromArgb(235, 241, 235));
            using var titleFont = new Font("Segoe UI", 9, FontStyle.Bold);
            using var labelFont = new Font("Segoe UI", 8);
            using var valueFont = new Font("Segoe UI", 8, FontStyle.Bold);

            g.DrawString("TOP 5 SẢN PHẨM BÁN CHẠY (7 NGÀY GẦN NHẤT)", titleFont, titleBrush, 16, 14);

            if (data.Count == 0)
            {
                g.DrawString("Chưa có dữ liệu bán hàng trong 7 ngày gần nhất.",
                    labelFont, textBrush, 18, 65);
                return;
            }

            decimal max = Math.Max(data.Max(x => x.SoLuongBan), 1);
            int left = 16;
            int right = chart.Width - 18;
            int labelWidth = Math.Min(145, Math.Max(95, chart.Width / 3));
            int barLeft = left + labelWidth;
            int barWidth = Math.Max(30, right - barLeft - 35);
            int startY = 58;
            int rowHeight = Math.Max(35, (chart.Height - 72) / 5);

            for (int i = 0; i < data.Count && i < 5; i++)
            {
                int y = startY + i * rowHeight;
                string name = $"{i + 1}. {data[i].TenSanPham}";

                using var nameFormat = new StringFormat
                {
                    Trimming = StringTrimming.EllipsisCharacter,
                    FormatFlags = StringFormatFlags.NoWrap,
                    LineAlignment = StringAlignment.Center
                };

                g.DrawString(
                    name,
                    labelFont,
                    textBrush,
                    new RectangleF(left, y - 1, labelWidth - 10, 16),
                    nameFormat
                );

                float trackY = y + 2;
                g.FillRectangle(trackBrush, barLeft, trackY, barWidth, 10);

                float fillWidth = (float)(data[i].SoLuongBan / max) * barWidth;
                if (fillWidth > 0)
                    g.FillRectangle(barBrush, barLeft, trackY, fillWidth, 10);

                g.DrawString(data[i].SoLuongBan.ToString("N0"),
                    valueFont, textBrush, barLeft + barWidth + 5, y + 1);
            }
        };

        return chart;
    }

    private void AddMetric(
        TableLayoutPanel parent,
        int column,
        string title,
        string value,
        string note,
        string symbol)
    {
        var card = CreateWhitePanel();
        card.Margin = new Padding(0, 0, 10, 0);
        card.Padding = new Padding(12);

        card.Controls.Add(new Label
        {
            Text = symbol,
            Width = 34,
            Height = 34,
            TextAlign = ContentAlignment.MiddleCenter,
            BackColor = AppTheme.GreenLight,
            ForeColor = AppTheme.Green,
            Font = new Font("Segoe UI", 13, FontStyle.Bold),
            Location = new Point(12, 12)
        });

        card.Controls.Add(new Label
        {
            Text = title,
            AutoSize = true,
            Font = new Font("Segoe UI", 7.5F, FontStyle.Bold),
            ForeColor = AppTheme.Muted,
            Location = new Point(54, 12)
        });

        card.Controls.Add(new Label
        {
            Text = value,
            AutoSize = true,
            Font = new Font("Segoe UI", 21, FontStyle.Bold),
            ForeColor = AppTheme.GreenDark,
            Location = new Point(54, 37)
        });

        card.Controls.Add(new Label
        {
            Text = note,
            AutoSize = true,
            Font = new Font("Segoe UI", 7.5F),
            ForeColor = AppTheme.Muted,
            Location = new Point(12, 105)
        });

        parent.Controls.Add(card, column, 0);
    }

    private Panel CreateWhitePanel()
    {
        return new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Margin = new Padding(0, 0, 10, 0)
        };
    }

    private void OpenModule(string name)
    {
        if (!HasPermission(name))
        {
            MessageBox.Show(
                "Tài khoản của bạn không có quyền truy cập chức năng này.",
                "Không có quyền truy cập",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return;
        }

        SetPage(name);
        content.Controls.Clear();

        Form form;

        if (name == "Bán hàng (POS)")
            form = new FrmPOS(currentUser!);
        else if (name == "Sản phẩm")
            form = new FrmSanPham(currentUser?.TenVaiTro ?? "");
        else if (name == "Nhà cung cấp")
            form = new FrmNhaCungCap(currentUser!);
        else if (name == "Hóa đơn")
            form = new FrmHoaDon(currentUser!);
        else if (name == "Kiểm kê kho")
            form = new FrmKiemKeKho(currentUser!);
        else if (name == "Nhập hàng")
            form = new FrmNhapHang(currentUser!);
        else if (name == "Lô hàng")
            form = new FrmLoHang(currentUser!);
        else if (name == "Điều chỉnh kho")
            form = new FrmDieuChinhKho(currentUser!);
        else if (name == "Hàng lỗi")
            form = new FrmHangLoi(currentUser!);
        else if (name == "Khách hàng")
            form = new FrmKhachHang(currentUser!);
        else if (name == "Danh mục sản phẩm")
            form = new FrmDanhMuc(currentUser!);
        else if (name == "Báo cáo thống kê")
            form = new FrmBaoCao(currentUser!);
        else if (name == "Nhân viên && tài khoản")
            form = new FrmNhanVien(currentUser!);
        else
            form = new FrmModule(name);

        form.TopLevel = false;
        form.FormBorderStyle = FormBorderStyle.None;
        form.Dock = DockStyle.Fill;
        content.Controls.Add(form);
        form.Show();

        if (navButtons.TryGetValue(name, out var button))
            SetActive(button);
    }
}
