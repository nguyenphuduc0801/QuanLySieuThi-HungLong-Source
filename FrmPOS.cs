
using System.Data;
using System.Drawing;
using System.Globalization;
using Microsoft.Data.SqlClient;
using System.Drawing.Printing;

namespace QuanLySieuThi;

public class FrmPOS : Form
{
    private readonly AuthenticatedUser currentUser;

    private TextBox txtScan = new();
    private TextBox txtCustomerSearch = new();
    private TextBox txtTransaction = new();
    private TextBox txtNote = new();
    private TextBox txtPointsToUse = new();
    private ListBox lstProductSuggestions = new();
    private System.Windows.Forms.Timer searchTimer = new();

    private class ProductSuggestion
    {
        public int Id { get; set; }
        public string SKU { get; set; } = "";
        public string Name { get; set; } = "";
        public string Unit { get; set; } = "";
        public decimal Price { get; set; }

        public override string ToString()
        {
            return $"{SKU} | {Name} | {Unit} | {Price:N0} đ";
        }
    }

    private Label lblCustomer = new();
    private Label lblTotal = new();
    private Label lblStaff = new();
    private Label lblPointsBalance = new();
    private Label lblPointsDiscount = new();

    private ComboBox cmbPayment = new();
    private DataGridView grid = new();

    private Button btnRemove = new();
    private Button btnPay = new();

    private int? maKhachHang = null;
    private string customerPhone = "Không có";
    private string customerName = "Khách lẻ";

    private long diemHienCo = 0;
    private bool isProcessing = false;
    // Đối tượng in hóa đơn
    private readonly PrintDocument invoicePrintDocument = new();

    // Dữ liệu các sản phẩm trên hóa đơn
    private List<ReceiptLine> receiptLines = new();

    private int printLineIndex = 0;
    private ReceiptHeader? receiptHeader;

    private class ReceiptHeader
    {
        public int InvoiceId { get; set; }
        public DateTime InvoiceDate { get; set; }
        public string StaffName { get; set; } = "";
        public string CustomerName { get; set; } = "Khách lẻ";
        public string CustomerPhone { get; set; } = "Không có";
        public string PaymentMethod { get; set; } = "";
        public decimal GoodsAmount { get; set; }
        public decimal Discount { get; set; }
        public int PointsUsed { get; set; }
        public decimal PointsDiscount { get; set; }
        public decimal FinalAmount { get; set; }
    }
    // Dữ liệu một dòng hóa đơn
    private class ReceiptLine
    {
        public string SKU { get; set; } = "";
        public string TenSanPham { get; set; } = "";
        public string DonViTinh { get; set; } = "";
        public decimal SoLuong { get; set; }
        public decimal DonGia { get; set; }
        public decimal GiamGia { get; set; }
        public decimal ThanhTien { get; set; }
    }
    public FrmPOS(AuthenticatedUser user)
    {
        currentUser = user ?? throw new ArgumentNullException(nameof(user));

        Text = "Bán hàng POS";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(850, 520);

        // Cấu hình in hóa đơn
        invoicePrintDocument.DocumentName = "Hóa đơn bán hàng Hưng Long";

        invoicePrintDocument.DefaultPageSettings.Landscape = false;
        invoicePrintDocument.DefaultPageSettings.Margins =
            new Margins(50, 50, 50, 50);

        invoicePrintDocument.BeginPrint += (_, _) =>
        {
            printLineIndex = 0;
        };

        invoicePrintDocument.PrintPage += InvoicePrintDocument_PrintPage;

        BuildInterface();

        Load += (_, _) => txtScan.Focus();
        invoicePrintDocument.DocumentName = "Hoa don ban hang";
        invoicePrintDocument.DefaultPageSettings.Landscape = false;
        invoicePrintDocument.DefaultPageSettings.Margins =
            new Margins(50, 50, 50, 50);
    }

    private void BuildInterface()
    {
        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas,
            Orientation = Orientation.Vertical,
            FixedPanel = FixedPanel.Panel2,
            Panel1MinSize = 0,
            Panel2MinSize = 0,
            SplitterWidth = 6
        };

        Controls.Add(split);

        void SetSplit()
        {
            if (!split.IsHandleCreated || split.IsDisposed)
                return;

            int maxDistance = Math.Max(
                0, split.Width - split.SplitterWidth);

            int usableWidth = Math.Max(
                0, split.ClientSize.Width - split.SplitterWidth);

            if (maxDistance == 0 || usableWidth == 0)
                return;

            int desired = (int)(usableWidth * 0.64);
            int safe = Math.Clamp(desired, 0, maxDistance);

            if (split.SplitterDistance != safe)
                split.SplitterDistance = safe;
        }

        split.HandleCreated += (_, _) => SetSplit();
        split.SizeChanged += (_, _) => SetSplit();
        split.Layout += (_, _) => SetSplit();

        BuildLeftPanel(split.Panel1);
        BuildRightPanel(split.Panel2);
    }

    // =========================================================
    // KHU VỰC BÊN TRÁI: SẢN PHẨM VÀ GIỎ HÀNG
    // =========================================================

    private void BuildLeftPanel(Control parent)
    {
        var left = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0, 0, 10, 0)
        };

        left.RowStyles.Add(new RowStyle(SizeType.Absolute, 100));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        parent.Controls.Add(left);

        var top = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = AppTheme.Canvas
        };

        top.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        top.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));

        txtScan = new TextBox
        {
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI", 12),
            PlaceholderText = "Quét SKU hoặc nhập mã sản phẩm...",
            Margin = new Padding(0, 4, 0, 4)
        };

        txtScan.TextChanged += (_, _) =>
        {
            searchTimer.Stop();

            if (string.IsNullOrWhiteSpace(txtScan.Text))
            {
                HideProductSuggestions();
                return;
            }

            searchTimer.Stop();
            searchTimer.Interval = 250;
            searchTimer.Tick -= SearchTimer_Tick;
            searchTimer.Tick += SearchTimer_Tick;
            searchTimer.Start();
        };

        txtScan.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Down &&
                lstProductSuggestions.Visible)
            {
                e.SuppressKeyPress = true;

                if (lstProductSuggestions.Items.Count > 0)
                {
                    lstProductSuggestions.SelectedIndex =
                        Math.Min(
                            lstProductSuggestions.SelectedIndex + 1,
                            lstProductSuggestions.Items.Count - 1);
                }

                return;
            }

            if (e.KeyCode == Keys.Up &&
                lstProductSuggestions.Visible)
            {
                e.SuppressKeyPress = true;

                if (lstProductSuggestions.Items.Count > 0)
                {
                    lstProductSuggestions.SelectedIndex =
                        Math.Max(
                            lstProductSuggestions.SelectedIndex - 1,
                            0);
                }

                return;
            }

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

                if (lstProductSuggestions.Visible &&
                    lstProductSuggestions.SelectedItem is ProductSuggestion)
                {
                    SelectSuggestedProduct();
                }
                else
                {
                    AddProduct();
                }
            }

            if (e.KeyCode == Keys.Escape)
            {
                HideProductSuggestions();
            }
        };

        top.Controls.Add(txtScan, 0, 0);

        var actions = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0, 5, 0, 0),
            WrapContents = false
        };

        btnRemove = AppTheme.MakeButton(
    "Xóa dòng", AppTheme.Red, Color.White, 100);

        btnRemove.Click += (_, _) => RemoveSelectedProduct();

        actions.Controls.Add(btnRemove);

        top.Controls.Add(actions, 0, 1);
        left.Controls.Add(top, 0, 0);

        grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoGenerateColumns = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            BackgroundColor = Color.White
        };

        AppTheme.StyleGrid(grid);
        grid.ColumnHeadersDefaultCellStyle.Font =
    new Font("Segoe UI", 9, FontStyle.Bold);

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "ma_san_pham",
            HeaderText = "Mã SP",
            Visible = false
        });

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "sku",
            HeaderText = "SKU",
            FillWeight = 75,
            ReadOnly = true
        });

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "ten_san_pham",
            HeaderText = "Tên sản phẩm",
            FillWeight = 150,
            ReadOnly = true
        });

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "don_vi_tinh",
            HeaderText = "ĐVT",
            FillWeight = 55,
            ReadOnly = true
        });

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "so_luong",
            HeaderText = "SL",
            FillWeight = 65,
            ReadOnly = false
        });

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "don_gia",
            HeaderText = "Đơn giá",
            FillWeight = 90,
            ReadOnly = true
        });

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "tien_giam_gia",
            HeaderText = "Giảm giá",
            FillWeight = 85,
            ReadOnly = false
        });

        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "thanh_tien",
            HeaderText = "Thành tiền",
            FillWeight = 100,
            ReadOnly = true
        });

        grid.Columns["so_luong"]!.DefaultCellStyle.Format = "0.###";
        grid.Columns["don_gia"]!.DefaultCellStyle.Format = "N0";
        grid.Columns["tien_giam_gia"]!.DefaultCellStyle.Format = "N0";
        grid.Columns["thanh_tien"]!.DefaultCellStyle.Format = "N0";

        grid.CellEndEdit += (_, e) =>
        {
            if (e.RowIndex >= 0)
                RecalculateRow(e.RowIndex);
        };

        grid.DataError += (_, e) =>
        {
            e.ThrowException = false;
            MessageBox.Show("Dữ liệu nhập không hợp lệ.");
        };

        left.Controls.Add(grid, 0, 1);
        // Danh sách gợi ý sản phẩm
        lstProductSuggestions = new ListBox
        {
            Visible = false,
            Font = new Font("Segoe UI", 10),
            IntegralHeight = false,
            Height = 160,
            BorderStyle = BorderStyle.FixedSingle
        };

        parent.Controls.Add(lstProductSuggestions);
        lstProductSuggestions.BringToFront();

        lstProductSuggestions.MouseClick += (_, _) =>
        {
            SelectSuggestedProduct();
        };


        txtScan.LocationChanged += (_, _) => UpdateSuggestionPosition();
        txtScan.SizeChanged += (_, _) => UpdateSuggestionPosition();
        parent.SizeChanged += (_, _) =>
        {
            if (lstProductSuggestions.Visible)
                UpdateSuggestionPosition();
        };

        UpdateSuggestionPosition();
    }

    // =========================================================
    // KHU VỰC BÊN PHẢI: KHÁCH HÀNG, ĐIỂM VÀ THANH TOÁN
    // =========================================================

    private void BuildRightPanel(Control parent)
    {
        var right = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 9,
            BackColor = Color.White,
            Padding = new Padding(14)
        };

        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 72));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 82));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));

        parent.Controls.Add(right);

        right.Controls.Add(new Label
        {
            Text = "THÔNG TIN HÓA ĐƠN",
            Dock = DockStyle.Fill,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark,
            TextAlign = ContentAlignment.MiddleLeft
        }, 0, 0);

        // Thông tin khách hàng
        var customerPanel = new Panel
        {
            Dock = DockStyle.Fill
        };

        customerPanel.Controls.Add(new Label
        {
            Text = "Khách hàng",
            Dock = DockStyle.Top,
            Height = 20,
            ForeColor = AppTheme.Muted
        });

        var customerActions = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 35,
            WrapContents = false
        };

        txtCustomerSearch = new TextBox
        {
            Width = 170,
            Font = AppTheme.Body,
            PlaceholderText = "Tên, mã hoặc SĐT..."
        };

        var btnCustomer = AppTheme.MakeButton(
            "Tìm", AppTheme.Green, Color.White, 65);

        var btnClearCustomer = AppTheme.MakeButton(
            "Bỏ chọn", AppTheme.Red, Color.White, 75);

        btnCustomer.Click += (_, _) => SearchCustomer();

        btnClearCustomer.Click += (_, _) =>
        {
            maKhachHang = null;
            diemHienCo = 0;

            lblCustomer.Text = "Khách lẻ";
            lblPointsBalance.Text = "0 điểm";

            txtPointsToUse.Text = "0";

            UpdateTotal();
        };

        customerActions.Controls.Add(txtCustomerSearch);
        customerActions.Controls.Add(btnCustomer);
        customerActions.Controls.Add(btnClearCustomer);

        customerPanel.Controls.Add(customerActions);
        right.Controls.Add(customerPanel, 0, 1);

        // Nhân viên
        lblStaff = new Label
        {
            Text = "Nhân viên: " + currentUser.HoTen,
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Ink,
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft
        };

        right.Controls.Add(lblStaff, 0, 2);

        // Tổng thanh toán

        var totalPanel = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(0, 3, 0, 0)
        };

        totalPanel.Controls.Add(new Label
        {
            Text = "TỔNG THANH TOÁN",
            Dock = DockStyle.Top,
            Height = 26,
            ForeColor = AppTheme.Muted,
            Font = new Font("Segoe UI", 10, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft
        });

        lblTotal = new Label
        {
            Text = "0 đ",
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Green,
            Font = new Font("Segoe UI", 21, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(0, 5, 0, 0)
        };

        totalPanel.Controls.Add(lblTotal);
        right.Controls.Add(totalPanel, 0, 3);

        // Phương thức thanh toán
        var methodPanel = new Panel
        {
            Dock = DockStyle.Fill
        };

        methodPanel.Controls.Add(new Label
        {
            Text = "Phương thức thanh toán",
            Dock = DockStyle.Top,
            Height = 22,
            ForeColor = AppTheme.Muted
        });

        cmbPayment = new ComboBox
        {
            Dock = DockStyle.Bottom,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = AppTheme.Body
        };

        cmbPayment.Items.AddRange(new object[]
        {
            "Tiền mặt",
            "Chuyển khoản",
            "Thẻ ngân hàng",
            "QR"
        });

        cmbPayment.SelectedIndex = 0;
        methodPanel.Controls.Add(cmbPayment);

        right.Controls.Add(methodPanel, 0, 4);

        txtTransaction = AddInputField(
    right, 5, "Mã giao dịch (nếu có)");

        var transactionPanel = right.GetControlFromPosition(0, 5)!;

        void UpdateTransactionVisibility()
        {
            string method = cmbPayment.SelectedItem?.ToString() ?? "";

            bool showTransaction =
                method == "Chuyển khoản" ||
                method == "Thẻ ngân hàng" ||
                method == "QR";

            transactionPanel.Visible = showTransaction;

            right.RowStyles[5].Height = showTransaction ? 65 : 0;

            if (!showTransaction)
                txtTransaction.Clear();
        }

        cmbPayment.SelectedIndexChanged += (_, _) =>
            UpdateTransactionVisibility();

        UpdateTransactionVisibility();

        txtNote = AddInputField(
            right, 6, "Ghi chú");

        // Khu vực khách hàng và đổi điểm
        var loyaltyPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Margin = new Padding(0),
            Padding = new Padding(0)
        };

        loyaltyPanel.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 30));

        loyaltyPanel.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 30));

        loyaltyPanel.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 35));

        loyaltyPanel.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 28));

        lblCustomer = new Label
        {
            Text = "Khách lẻ",
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Ink,
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft
        };

        loyaltyPanel.Controls.Add(lblCustomer, 0, 0);

        var pointsBalancePanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0)
        };

        pointsBalancePanel.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 55));

        pointsBalancePanel.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 45));

        pointsBalancePanel.Controls.Add(new Label
        {
            Text = "Điểm hiện có:",
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = AppTheme.Muted
        }, 0, 0);

        lblPointsBalance = new Label
        {
            Text = "0 điểm",
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = AppTheme.GreenDark,
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
        };

        pointsBalancePanel.Controls.Add(lblPointsBalance, 1, 0);

        loyaltyPanel.Controls.Add(pointsBalancePanel, 0, 1);

        var pointsInputPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0)
        };

        pointsInputPanel.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 55));

        pointsInputPanel.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 45));

        pointsInputPanel.Controls.Add(new Label
        {
            Text = "Điểm muốn đổi:",
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = AppTheme.Muted
        }, 0, 0);

        txtPointsToUse = new TextBox
        {
            Text = "0",
            Dock = DockStyle.Fill,
            TextAlign = HorizontalAlignment.Right,
            Font = AppTheme.Body,
            Margin = new Padding(3, 5, 3, 3)
        };

        txtPointsToUse.TextChanged += (_, _) => UpdateTotal();

        pointsInputPanel.Controls.Add(txtPointsToUse, 1, 0);

        loyaltyPanel.Controls.Add(pointsInputPanel, 0, 2);

        lblPointsDiscount = new Label
        {
            Text = "Giảm do đổi điểm: 0 đ",
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.Green,
            Font = new Font("Segoe UI", 9, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft
        };

        loyaltyPanel.Controls.Add(lblPointsDiscount, 0, 3);

        right.Controls.Add(loyaltyPanel, 0, 7);

        // Nút thanh toán
        btnPay = AppTheme.MakeButton(
            "THANH TOÁN", AppTheme.Green, Color.White, 220);

        btnPay.Dock = DockStyle.Fill;
        btnPay.Click += (_, _) => Pay();

        right.Controls.Add(btnPay, 0, 8);
    }

    private static TextBox AddInputField(
        TableLayoutPanel parent,
        int row,
        string caption)
    {
        var panel = new Panel
        {
            Dock = DockStyle.Fill
        };

        panel.Controls.Add(new Label
        {
            Text = caption,
            Dock = DockStyle.Top,
            Height = 20,
            ForeColor = AppTheme.Muted
        });

        var input = new TextBox
        {
            Dock = DockStyle.Bottom,
            Font = AppTheme.Body
        };

        panel.Controls.Add(input);
        parent.Controls.Add(panel, 0, row);

        return input;
    }

    // =========================================================
    // SẢN PHẨM VÀ GIỎ HÀNG
    // =========================================================

    private void AddProduct()
    {
        string keyword = txtScan.Text.Trim();

        if (string.IsNullOrWhiteSpace(keyword))
        {
            MessageBox.Show("Vui lòng nhập SKU hoặc mã sản phẩm.");
            txtScan.Focus();
            return;
        }

        try
        {
            using var connection = Database.GetConnection();

            using var command = new SqlCommand(@"
            SELECT
                ma_san_pham,
                sku,
                ten_san_pham,
                don_vi_tinh,
                gia_ban
            FROM dbo.SAN_PHAM
            WHERE trang_thai = 'DangBan'
              AND
              (
                  sku = @keyword
                  OR CAST(ma_san_pham AS VARCHAR(20)) = @keyword
              );",
                connection);

            command.Parameters.Add(
                "@keyword", SqlDbType.NVarChar, 300).Value = keyword;

            connection.Open();

            using var reader = command.ExecuteReader();

            if (reader.Read())
            {
                int id = Convert.ToInt32(reader["ma_san_pham"]);
                string sku = Convert.ToString(reader["sku"]) ?? "";
                string name = Convert.ToString(reader["ten_san_pham"]) ?? "";
                string unit = Convert.ToString(reader["don_vi_tinh"]) ?? "";
                decimal price = Convert.ToDecimal(reader["gia_ban"]);

                AddProductToGrid(id, sku, name, unit, price);

                searchTimer.Stop();
                HideProductSuggestions();

                txtScan.Clear();
                txtScan.Focus();

                return;
            }

            // Không tìm thấy SKU hoặc mã chính xác:
            // chuyển sang tìm theo tên để người bán tự chọn.
            searchTimer.Stop();
            LoadProductSuggestions(keyword);

            if (!lstProductSuggestions.Visible)
            {
                MessageBox.Show(
                    "Không tìm thấy sản phẩm phù hợp.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                txtScan.SelectAll();
                txtScan.Focus();
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tìm sản phẩm.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
    private void UpdateSuggestionPosition()
    {
        if (txtScan.IsDisposed ||
            lstProductSuggestions.IsDisposed ||
            lstProductSuggestions.Parent == null)
            return;

        Control parent = lstProductSuggestions.Parent;

        Point screenPoint = txtScan.PointToScreen(
            new Point(0, txtScan.Height));

        Point parentPoint = parent.PointToClient(screenPoint);

        lstProductSuggestions.Location = parentPoint;

        lstProductSuggestions.Width = Math.Max(
            100,
            Math.Min(
                parent.ClientSize.Width - parentPoint.X,
                Math.Max(txtScan.Width, 450)));
    }
    private void SearchTimer_Tick(object? sender, EventArgs e)
    {
        searchTimer.Stop();

        string keyword = txtScan.Text.Trim();

        if (keyword.Length == 0)
        {
            HideProductSuggestions();
            return;
        }

        LoadProductSuggestions(keyword);
    }

    private void LoadProductSuggestions(string keyword)
    {
        try
        {
            using var connection = Database.GetConnection();

            using var command = new SqlCommand(@"
            SELECT TOP 20
                ma_san_pham,
                sku,
                ten_san_pham,
                don_vi_tinh,
                gia_ban
            FROM dbo.SAN_PHAM
            WHERE trang_thai = 'DangBan'
              AND
              (
                  sku = @keyword
                  OR CAST(ma_san_pham AS VARCHAR(20)) = @keyword
                  OR sku LIKE @skuPattern
                  OR ten_san_pham LIKE @pattern
              )
            ORDER BY
                CASE
                    WHEN sku = @keyword THEN 1
                    WHEN CAST(ma_san_pham AS VARCHAR(20)) = @keyword THEN 2
                    WHEN sku LIKE @skuPattern THEN 3
                    ELSE 4
                END,
                ten_san_pham,
                sku;",
                connection);

            command.Parameters.Add(
                "@keyword", SqlDbType.NVarChar, 300).Value = keyword;

            command.Parameters.Add(
                "@skuPattern", SqlDbType.NVarChar, 302).Value =
                keyword + "%";

            command.Parameters.Add(
                "@pattern", SqlDbType.NVarChar, 302).Value =
                "%" + keyword + "%";

            connection.Open();

            using var reader = command.ExecuteReader();

            var suggestions = new List<ProductSuggestion>();

            while (reader.Read())
            {
                suggestions.Add(new ProductSuggestion
                {
                    Id = Convert.ToInt32(reader["ma_san_pham"]),
                    SKU = Convert.ToString(reader["sku"]) ?? "",
                    Name = Convert.ToString(reader["ten_san_pham"]) ?? "",
                    Unit = Convert.ToString(reader["don_vi_tinh"]) ?? "",
                    Price = Convert.ToDecimal(reader["gia_ban"])
                });
            }

            lstProductSuggestions.BeginUpdate();
            lstProductSuggestions.Items.Clear();

            foreach (var item in suggestions)
                lstProductSuggestions.Items.Add(item);

            lstProductSuggestions.EndUpdate();

            if (suggestions.Count == 0)
            {
                HideProductSuggestions();
                return;
            }

            UpdateSuggestionPosition();

            lstProductSuggestions.Visible = true;
            lstProductSuggestions.BringToFront();

            // Không tự chọn kết quả đầu tiên.
            lstProductSuggestions.SelectedIndex = -1;
        }
        catch (Exception ex)
        {
            HideProductSuggestions();

            MessageBox.Show(
                "Không thể tìm sản phẩm.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void SelectSuggestedProduct()
    {
        if (lstProductSuggestions.SelectedItem
            is not ProductSuggestion product)
        {
            return;
        }

        AddProductToGrid(
            product.Id,
            product.SKU,
            product.Name,
            product.Unit,
            product.Price);

        searchTimer.Stop();
        HideProductSuggestions();

        txtScan.Clear();
        txtScan.Focus();
    }

    private void HideProductSuggestions()
    {
        if (lstProductSuggestions == null ||
            lstProductSuggestions.IsDisposed)
        {
            return;
        }

        lstProductSuggestions.Visible = false;
        lstProductSuggestions.Items.Clear();
    }
    private void AddProductToGrid(
        int id,
        string sku,
        string name,
        string unit,
        decimal price)
    {
        foreach (DataGridViewRow row in grid.Rows)
        {
            if (Convert.ToInt32(row.Cells["ma_san_pham"].Value) == id)
            {
                decimal quantity = GetDecimal(
                    row.Cells["so_luong"].Value);

                row.Cells["so_luong"].Value = quantity + 1;

                RecalculateRow(row.Index);
                return;
            }
        }

        int index = grid.Rows.Add(
            id,
            sku,
            name,
            unit,
            1m,
            price,
            0m,
            price);

        grid.ClearSelection();
        grid.Rows[index].Selected = true;
        grid.FirstDisplayedScrollingRowIndex = index;

        UpdateTotal();
    }

    private void RemoveSelectedProduct()
    {
        if (grid.CurrentRow == null)
        {
            MessageBox.Show("Vui lòng chọn sản phẩm cần xóa.");
            return;
        }

        grid.Rows.Remove(grid.CurrentRow);
        UpdateTotal();
    }

    private void RecalculateRow(int rowIndex)
    {
        if (rowIndex < 0 || rowIndex >= grid.Rows.Count)
            return;

        var row = grid.Rows[rowIndex];

        decimal quantity = GetDecimal(
            row.Cells["so_luong"].Value);

        decimal price = GetDecimal(
            row.Cells["don_gia"].Value);

        decimal discount = GetDecimal(
            row.Cells["tien_giam_gia"].Value);

        if (quantity <= 0)
        {
            MessageBox.Show("Số lượng phải lớn hơn 0.");

            row.Cells["so_luong"].Value = 1m;
            quantity = 1m;
        }

        decimal goodsAmount = Math.Round(
            quantity * price, 2);

        if (discount < 0 || discount > goodsAmount)
        {
            MessageBox.Show("Tiền giảm giá không hợp lệ.");

            row.Cells["tien_giam_gia"].Value = 0m;
            discount = 0;
        }

        row.Cells["thanh_tien"].Value =
            Math.Round(goodsAmount - discount, 2);

        UpdateTotal();
    }

    private void UpdateTotal()
    {
        if (lblTotal == null || txtPointsToUse == null)
            return;

        decimal cartTotal = 0;

        foreach (DataGridViewRow row in grid.Rows)
        {
            cartTotal += GetDecimal(
                row.Cells["thanh_tien"].Value);
        }

        string input = txtPointsToUse.Text.Trim();

        // Ô điểm trống được hiểu là không đổi điểm.
        int points = 0;

        if (input.Length > 0 &&
            !int.TryParse(input, out points))
        {
            lblPointsDiscount.Text =
                "Số điểm nhập không hợp lệ.";

            lblTotal.Text = cartTotal.ToString("N0") + " đ";
            return;
        }

        if (!ValidatePoints(
            points,
            cartTotal,
            out decimal discount,
            out string error))
        {
            lblPointsDiscount.Text = error;
            lblTotal.Text = cartTotal.ToString("N0") + " đ";
            return;
        }

        lblPointsDiscount.Text =
            "Giảm do đổi điểm: " + discount.ToString("N0") + " đ";

        decimal amount = cartTotal - discount;

        lblTotal.Text = amount.ToString("N0") + " đ";
    }

    // =========================================================
    // ĐỔI ĐIỂM THƯỞNG
    // =========================================================

    private bool ValidatePoints(
        int points,
        decimal cartTotal,
        out decimal discount,
        out string error)
    {
        discount = 0;
        error = "";

        if (points < 0)
        {
            error = "Số điểm sử dụng không hợp lệ.";
            return false;
        }

        if (points == 0)
            return true;

        if (!maKhachHang.HasValue)
        {
            error = "Vui lòng chọn khách hàng trước khi đổi điểm.";
            return false;
        }

        if (points < 100)
        {
            error = "Số điểm đổi tối thiểu là 100 điểm.";
            return false;
        }

        if (points > diemHienCo)
        {
            error = "Khách hàng không đủ điểm để đổi.";
            return false;
        }

        discount = points * 100m;

        if (discount >= cartTotal)
        {
            error =
                "Tiền giảm do đổi điểm phải nhỏ hơn tổng tiền hóa đơn.";

            discount = 0;
            return false;
        }

        return true;
    }

    private void LoadCustomerPoints(int customerId)
    {
        try
        {
            using var connection = Database.GetConnection();

            using var command = new SqlCommand(@"
                SELECT ISNULL
                (
                    SUM
                    (
                        CASE
                            WHEN loai_giao_dich IN
                                ('TichDiem', 'DieuChinhTang')
                                THEN CAST(so_diem AS BIGINT)

                            WHEN loai_giao_dich IN
                                ('SuDung', 'DieuChinhGiam')
                                THEN -CAST(so_diem AS BIGINT)

                            ELSE 0
                        END
                    ),
                    0
                )
                FROM dbo.GIAO_DICH_DIEM
                WHERE ma_khach_hang = @id;",
                connection);

            command.Parameters.Add(
                "@id", SqlDbType.Int).Value = customerId;

            connection.Open();

            diemHienCo = Convert.ToInt64(
                command.ExecuteScalar());

            lblPointsBalance.Text =
                diemHienCo.ToString("N0") + " điểm";

            UpdateTotal();
        }
        catch (Exception ex)
        {
            diemHienCo = 0;

            lblPointsBalance.Text = "Không tải được điểm";

            MessageBox.Show(
                "Không thể tải điểm khách hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =========================================================
    // TIỆN ÍCH ĐỌC DỮ LIỆU
    // =========================================================

    private static decimal GetDecimal(object? value)
    {
        if (value == null || value == DBNull.Value)
            return 0;

        if (decimal.TryParse(
            Convert.ToString(value),
            NumberStyles.Any,
            CultureInfo.CurrentCulture,
            out decimal result))
        {
            return result;
        }

        if (decimal.TryParse(
            Convert.ToString(value),
            NumberStyles.Any,
            CultureInfo.InvariantCulture,
            out result))
        {
            return result;
        }

        return 0;
    }

    // =========================================================
    // TÌM VÀ CHỌN KHÁCH HÀNG
    // =========================================================

    private void SearchCustomer()
    {
        string keyword = txtCustomerSearch.Text.Trim();

        if (string.IsNullOrWhiteSpace(keyword))
        {
            MessageBox.Show(
                "Vui lòng nhập mã, tên hoặc số điện thoại khách hàng.");

            return;
        }

        try
        {
            using var connection = Database.GetConnection();

            using var command = new SqlCommand(@"
                SELECT TOP 100
                    ma_khach_hang,
                    ho_ten,
                    so_dien_thoai
                FROM dbo.KHACH_HANG
                WHERE trang_thai = 'HoatDong'
                  AND
                  (
                      CAST(ma_khach_hang AS VARCHAR(20)) = @keyword
                      OR so_dien_thoai = @keyword
                      OR ho_ten LIKE @pattern
                  )
                ORDER BY
                    CASE
                        WHEN CAST(ma_khach_hang AS VARCHAR(20)) = @keyword
                            THEN 1
                        WHEN so_dien_thoai = @keyword
                            THEN 2
                        ELSE 3
                    END;",
                connection);

            command.Parameters.Add(
                "@keyword", SqlDbType.NVarChar, 200).Value = keyword;

            command.Parameters.Add(
                "@pattern", SqlDbType.NVarChar, 202).Value =
                "%" + keyword + "%";

            var table = new DataTable();

            using var adapter = new SqlDataAdapter(command);
            adapter.Fill(table);

            if (table.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Không tìm thấy khách hàng đang hoạt động.");

                return;
            }

            using var dialog = new Form
            {
                Text = "Chọn khách hàng",
                StartPosition = FormStartPosition.CenterParent,
                Size = new Size(650, 400),
                MinimumSize = new Size(500, 300),
                BackColor = Color.White
            };

            var resultGrid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AutoGenerateColumns = false,
                AutoSizeColumnsMode =
                    DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode =
                    DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                AllowUserToAddRows = false,
                RowHeadersVisible = false
            };

            resultGrid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "ma_khach_hang",
                DataPropertyName = "ma_khach_hang",
                HeaderText = "Mã khách hàng",
                FillWeight = 70
            });

            resultGrid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "ho_ten",
                DataPropertyName = "ho_ten",
                HeaderText = "Họ tên khách hàng",
                FillWeight = 150
            });

            resultGrid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "so_dien_thoai",
                DataPropertyName = "so_dien_thoai",
                HeaderText = "Số điện thoại",
                FillWeight = 110
            });

            resultGrid.DataSource = table;

            AppTheme.StyleGrid(resultGrid);

            var bottom = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 50,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(8)
            };

            var choose = AppTheme.MakeButton(
                "Chọn khách hàng", AppTheme.Green, Color.White, 145);

            var cancel = AppTheme.MakeButton(
                "Đóng", AppTheme.Red, Color.White, 80);

            int? selectedId = null;
            string selectedName = "";
            string selectedPhone = "Không có";

            choose.Click += (_, _) =>
            {
                if (resultGrid.CurrentRow == null)
                    return;

                selectedId = Convert.ToInt32(
                    resultGrid.CurrentRow.Cells["ma_khach_hang"].Value);

                selectedName = Convert.ToString(
                    resultGrid.CurrentRow.Cells["ho_ten"].Value) ?? "";

                selectedPhone = Convert.ToString(
                    resultGrid.CurrentRow.Cells["so_dien_thoai"].Value) ?? "Không có";

                dialog.DialogResult = DialogResult.OK;
                dialog.Close();
            };

            resultGrid.CellDoubleClick += (_, _) =>
                choose.PerformClick();

            cancel.Click += (_, _) =>
            {
                dialog.DialogResult = DialogResult.Cancel;
                dialog.Close();
            };

            bottom.Controls.Add(choose);
            bottom.Controls.Add(cancel);

            dialog.Controls.Add(resultGrid);
            dialog.Controls.Add(bottom);

            if (dialog.ShowDialog(this) == DialogResult.OK &&
                selectedId.HasValue)
            {
                maKhachHang = selectedId.Value;
                customerName = selectedName;
                customerPhone = selectedPhone;
                lblCustomer.Text =
                    "KH: " + selectedName +
                    " (Mã: " + maKhachHang + ")";

                txtPointsToUse.Text = "0";

                LoadCustomerPoints(maKhachHang.Value);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tìm khách hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =========================================================
    // THANH TOÁN
    // =========================================================

    private void Pay()
    {
        if (isProcessing)
            return;

        if (grid.Rows.Count == 0)
        {
            MessageBox.Show("Giỏ hàng chưa có sản phẩm.");
            return;
        }

        grid.EndEdit();

        decimal total = 0;

        foreach (DataGridViewRow row in grid.Rows)
        {
            decimal quantity = GetDecimal(
                row.Cells["so_luong"].Value);

            decimal discount = GetDecimal(
                row.Cells["tien_giam_gia"].Value);

            decimal price = GetDecimal(
                row.Cells["don_gia"].Value);

            if (quantity <= 0 ||
                discount < 0 ||
                discount > quantity * price)
            {
                MessageBox.Show(
                    "Vui lòng kiểm tra số lượng và giảm giá.");

                return;
            }

            total += GetDecimal(
                row.Cells["thanh_tien"].Value);
        }

        if (total <= 0)
        {
            MessageBox.Show(
                "Tổng thanh toán phải lớn hơn 0.");

            return;
        }

        // Đọc số điểm muốn sử dụng.
        string pointsInput = txtPointsToUse.Text.Trim();

        int pointsToUse = 0;

        if (pointsInput.Length > 0 &&
            !int.TryParse(pointsInput, out pointsToUse))
        {
            MessageBox.Show(
                "Số điểm muốn sử dụng không hợp lệ.");

            txtPointsToUse.Focus();
            return;
        }

        if (!ValidatePoints(
            pointsToUse,
            total,
            out decimal pointsDiscount,
            out string pointsError))
        {
            MessageBox.Show(pointsError);

            txtPointsToUse.Focus();
            return;
        }

        decimal amountToPay = total - pointsDiscount;

        if (amountToPay <= 0)
        {
            MessageBox.Show(
                "Số tiền cần thanh toán phải lớn hơn 0.");

            return;
        }

        string paymentMethod =
            cmbPayment.SelectedItem?.ToString() ?? "";

        string sqlPaymentMethod = paymentMethod switch
        {
            "Tiền mặt" => "TienMat",
            "Chuyển khoản" => "ChuyenKhoan",
            "Thẻ ngân hàng" => "TheNganHang",
            "QR" => "QR",
            _ => ""
        };

        if (string.IsNullOrEmpty(sqlPaymentMethod))
        {
            MessageBox.Show(
                "Phương thức thanh toán không hợp lệ.");

            return;
        }

        var confirm = MessageBox.Show(
            "Xác nhận thanh toán hóa đơn?\n\n" +
            "Tổng tiền hàng sau giảm giá sản phẩm: " +
            total.ToString("N0") + " đ\n" +
            "Điểm sử dụng: " +
            pointsToUse.ToString("N0") + " điểm\n" +
            "Giảm do đổi điểm: " +
            pointsDiscount.ToString("N0") + " đ\n" +
            "CẦN THANH TOÁN: " +
            amountToPay.ToString("N0") + " đ\n" +
            "Phương thức: " + paymentMethod,
            "Xác nhận bán hàng",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question);

        if (confirm != DialogResult.Yes)
            return;

        isProcessing = true;
        btnPay.Enabled = false;

        try
        {
            DataTable details = new DataTable();

            details.Columns.Add(
                "ma_san_pham", typeof(int));

            details.Columns.Add(
                "so_luong", typeof(decimal));

            details.Columns.Add(
                "tien_giam_gia", typeof(decimal));

            foreach (DataGridViewRow row in grid.Rows)
            {
                details.Rows.Add(
                    Convert.ToInt32(
                        row.Cells["ma_san_pham"].Value),

                    GetDecimal(
                        row.Cells["so_luong"].Value),

                    GetDecimal(
                        row.Cells["tien_giam_gia"].Value));
            }

            using var connection = Database.GetConnection();

            using var command = new SqlCommand(
                "dbo.sp_BanHang",
                connection);

            command.CommandType =
                CommandType.StoredProcedure;

            command.Parameters.Add(
                "@ma_nhan_vien",
                SqlDbType.Int).Value =
                currentUser.MaNhanVien;

            command.Parameters.Add(
                "@phuong_thuc",
                SqlDbType.VarChar,
                30).Value = sqlPaymentMethod;

            var detailParameter = command.Parameters.Add(
                "@ChiTiet",
                SqlDbType.Structured);

            detailParameter.TypeName =
                "dbo.TVP_ChiTietBanHang";

            detailParameter.Value = details;

            command.Parameters.Add(
                "@ma_khach_hang",
                SqlDbType.Int).Value =
                maKhachHang.HasValue
                    ? maKhachHang.Value
                    : DBNull.Value;

            command.Parameters.Add(
                "@ma_giao_dich",
                SqlDbType.VarChar,
                100).Value =
                string.IsNullOrWhiteSpace(txtTransaction.Text)
                    ? DBNull.Value
                    : txtTransaction.Text.Trim();

            command.Parameters.Add(
                "@ghi_chu",
                SqlDbType.NVarChar,
                255).Value =
                string.IsNullOrWhiteSpace(txtNote.Text)
                    ? DBNull.Value
                    : txtNote.Text.Trim();

            // Tham số mới: số điểm muốn đổi.
            command.Parameters.Add(
                "@SoDiemSuDung",
                SqlDbType.Int).Value = pointsToUse;

            connection.Open();

            using var reader = command.ExecuteReader();

            if (!reader.Read())
            {
                throw new Exception(
                    "Thủ tục không trả về kết quả hóa đơn.");
            }

            int invoiceId = Convert.ToInt32(
                reader["ma_hoa_don"]);
            receiptLines = grid.Rows
    .Cast<DataGridViewRow>()
    .Select(row => new ReceiptLine
    {
        SKU = Convert.ToString(row.Cells["sku"].Value) ?? "",
        TenSanPham = Convert.ToString(row.Cells["ten_san_pham"].Value) ?? "",
        DonViTinh = Convert.ToString(row.Cells["don_vi_tinh"].Value) ?? "",
        SoLuong = GetDecimal(row.Cells["so_luong"].Value),
        DonGia = GetDecimal(row.Cells["don_gia"].Value),
        GiamGia = GetDecimal(row.Cells["tien_giam_gia"].Value),
        ThanhTien = GetDecimal(row.Cells["thanh_tien"].Value)
    })
    .ToList();
            decimal amount = Convert.ToDecimal(
                reader["tong_thanh_toan"]);

            decimal invoiceDiscount = Convert.ToDecimal(
                reader["tong_giam_gia"]);

            decimal goodsAmount = Convert.ToDecimal(
                reader["tong_tien_hang"]);

            string status = Convert.ToString(
                reader["trang_thai"]) ?? "";
            receiptHeader = new ReceiptHeader
            {
                InvoiceId = invoiceId,
                InvoiceDate = DateTime.Now,
                StaffName = currentUser.HoTen,
                CustomerName = customerName,
                CustomerPhone = customerPhone,
                PaymentMethod = paymentMethod,
                GoodsAmount = goodsAmount,
                Discount = invoiceDiscount,
                PointsUsed = pointsToUse,
                PointsDiscount = pointsDiscount,
                FinalAmount = amount
            };

            MessageBox.Show(
                "BÁN HÀNG THÀNH CÔNG!\n\n" +
                "Mã hóa đơn: " + invoiceId + "\n" +
                "Tổng tiền hàng: " +
                goodsAmount.ToString("N0") + " đ\n" +
                "Tổng giảm giá: " +
                invoiceDiscount.ToString("N0") + " đ\n" +
                "Điểm đã sử dụng: " +
                pointsToUse.ToString("N0") + " điểm\n" +
                "Giảm do đổi điểm: " +
                pointsDiscount.ToString("N0") + " đ\n" +
                "Tổng thanh toán: " +
                amount.ToString("N0") + " đ\n" +
                "Trạng thái: " + status,
                "Thanh toán thành công",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            using (var invoiceForm = new FrmHoaDon(currentUser))
            {
                invoiceForm.PreviewInvoice(invoiceId);
            }

            ClearInvoice();
        }
        catch (SqlException ex)
        {
            MessageBox.Show(
                "Không thể hoàn tất giao dịch.\n\n" + ex.Message,
                "Lỗi bán hàng",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Đã xảy ra lỗi khi thanh toán.\n\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        finally
        {
            isProcessing = false;
            btnPay.Enabled = true;
        }
    }

    // =========================================================
    // LÀM MỚI HÓA ĐƠN
    // =========================================================

    private void ClearInvoice()
    {
        grid.Rows.Clear();

        maKhachHang = null;
        customerName = "Khách lẻ";
        customerPhone = "Không có";
        diemHienCo = 0;

        lblCustomer.Text = "Khách lẻ";
        lblPointsBalance.Text = "0 điểm";

        txtPointsToUse.Text = "0";
        lblPointsDiscount.Text = "Giảm do đổi điểm: 0 đ";

        txtCustomerSearch.Clear();
        txtTransaction.Clear();
        txtNote.Clear();
        txtScan.Clear();

        cmbPayment.SelectedIndex = 0;

        UpdateTotal();

        txtScan.Focus();
    }

    private void InvoicePrintDocument_PrintPage(
        object sender,
        PrintPageEventArgs e)
    {
        if (receiptHeader == null)
        {
            e.HasMorePages = false;
            return;
        }

        Graphics g = e.Graphics;
        float x = e.MarginBounds.Left;
        float y = e.MarginBounds.Top;
        float width = e.MarginBounds.Width;

        using Font titleFont = new("Segoe UI", 18, FontStyle.Bold);
        using Font headingFont = new("Segoe UI", 12, FontStyle.Bold);
        using Font normalFont = new("Segoe UI", 10);
        using Font boldFont = new("Segoe UI", 10, FontStyle.Bold);
        using Font smallFont = new("Segoe UI", 9);

        using Brush brush = new SolidBrush(Color.Black);
        using Pen pen = new(Color.Black);

        // Tiêu đề chỉ in ở trang đầu tiên
        if (printLineIndex == 0)
        {
            g.DrawString("HƯNG LONG MINI MART", titleFont, brush, x, y);

            y += 35;

            g.DrawString("HÓA ĐƠN BÁN HÀNG", headingFont, brush, x, y);

            y += 30;

            g.DrawString(
                "Mã hóa đơn: " + receiptHeader.InvoiceId,
                normalFont, brush, x, y);

            y += 20;

            g.DrawString(
                "Ngày lập: " + receiptHeader.InvoiceDate.ToString("dd/MM/yyyy HH:mm"),
                normalFont, brush, x, y);

            y += 20;

            g.DrawString(
                "Nhân viên: " + receiptHeader.StaffName,
                normalFont, brush, x, y);

            y += 20;

            g.DrawString(
                "Khách hàng: " + receiptHeader.CustomerName,
                normalFont, brush, x, y);

            y += 20;

            g.DrawString(
                "Điện thoại: " + receiptHeader.CustomerPhone, 
                normalFont, brush, x, y);
            y += 20;
        }

        g.DrawLine(pen, x, y, x + width, y);
        y += 8;

        // Tiêu đề bảng sản phẩm
        g.DrawString("Sản phẩm", boldFont, brush, x, y);
        g.DrawString("SL", boldFont, brush, x + width * 0.55f, y);
        g.DrawString("Đơn giá", boldFont, brush, x + width * 0.65f, y);
        g.DrawString("Thành tiền", boldFont, brush, x + width * 0.82f, y);

        y += 22;

        g.DrawLine(pen, x, y, x + width, y);
        y += 8;

        // In từng sản phẩm
        while (printLineIndex < receiptLines.Count)
        {
            if (y + 45 > e.MarginBounds.Bottom - 170)
            {
                e.HasMorePages = true;
                return;
            }

            ReceiptLine item = receiptLines[printLineIndex];

            g.DrawString(
                item.TenSanPham,
                normalFont,
                brush,
                new RectangleF(x, y, width * 0.53f, 35));

            g.DrawString(
                item.SoLuong.ToString("0.###"),
                smallFont,
                brush,
                x + width * 0.55f,
                y);

            g.DrawString(
                item.DonGia.ToString("N0"),
                smallFont,
                brush,
                x + width * 0.65f,
                y);

            g.DrawString(
                item.ThanhTien.ToString("N0"),
                smallFont,
                brush,
                x + width * 0.82f,
                y);

            y += 40;
            printLineIndex++;
        }

        // Tổng tiền chỉ in ở trang cuối
        y += 10;

        g.DrawLine(pen, x, y, x + width, y);
        y += 15;

        g.DrawString(
            "Tổng tiền hàng: " + receiptHeader.GoodsAmount.ToString("N0") + " đ",
            normalFont, brush, x, y);

        y += 22;

        g.DrawString(
            "Tổng giảm giá: " + receiptHeader.Discount.ToString("N0") + " đ",
            normalFont, brush, x, y);

        y += 22;

        g.DrawString(
            "Điểm đã sử dụng: " + receiptHeader.PointsUsed.ToString("N0"),
            normalFont, brush, x, y);

        y += 22;

        g.DrawString(
            "Giảm do đổi điểm: " + receiptHeader.PointsDiscount.ToString("N0") + " đ",
            normalFont, brush, x, y);

        y += 30;

        g.DrawString(
            "TỔNG THANH TOÁN: " + receiptHeader.FinalAmount.ToString("N0") + " đ",
            headingFont, brush, x, y);

        y += 30;

        g.DrawString(
            "Phương thức thanh toán: " + receiptHeader.PaymentMethod,
            normalFont, brush, x, y);

        y += 35;

        g.DrawString("Cảm ơn quý khách và hẹn gặp lại!",
            normalFont, brush, x, y);

        e.HasMorePages = false;
    }
    private void ShowInvoicePreview()
    {
        using PrintPreviewDialog preview = new PrintPreviewDialog();

        preview.Document = invoicePrintDocument;
        preview.Width = 1000;
        preview.Height = 700;

        preview.StartPosition = FormStartPosition.CenterScreen;
        preview.ShowDialog(this);
    }
}
