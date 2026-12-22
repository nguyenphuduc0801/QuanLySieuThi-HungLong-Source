
using System.Data;
using System.Drawing;
using System.Globalization;
using Microsoft.Data.SqlClient;
using System.Drawing.Printing;

namespace QuanLySieuThi;

public class FrmNhapHang : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly TabControl tabs = new();
    private FrmDonDatHang? frmDonDatHang;
    private readonly ComboBox cboNhaCungCap = new();
    private readonly ComboBox cboHinhThucNhap = new();
    private readonly ComboBox cboDonDatHang = new();
    private readonly TextBox txtSoChungTu = new();
    private readonly TextBox txtGhiChu = new();

    private readonly DataGridView dgvItems = new();
    private readonly DataGridView dgvHistory = new();
    private readonly DataGridView dgvDetails = new();

    private readonly Label lblTotal = new();
    private readonly Label lblHistoryTitle = new();

    private Button btnAddRow = new();
    private Button btnRemoveRow = new();
    private Button btnSave = new();
    private Button btnRefresh = new();

    private readonly Button btnPreviewPrint = new();
    private readonly Button btnPrint = new();

    private readonly PrintDocument printDocument = new();
    private readonly PrintPreviewDialog printPreviewDialog = new();

    private DataTable? printDetails;
    private DataRow? printHeader;
    private int printRowIndex;

    private DataTable? products;
    private readonly Dictionary<int, decimal> orderRemainingQuantities = new();
    public FrmNhapHang(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "Nhập hàng";
        BackColor = AppTheme.Canvas;
        Font = AppTheme.Body;
        MinimumSize = new Size(1000, 650);
        Dock = DockStyle.Fill;

        BuildInterface();

        printDocument.BeginPrint += (_, _) =>
        {
            printRowIndex = 0;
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
            if (currentUser.TenVaiTro != "QuanTriVien" &&
                currentUser.TenVaiTro != "NhanVienKho")
            {
                MessageBox.Show(
                    "Tài khoản không có quyền sử dụng chức năng nhập hàng.",
                    "Không có quyền",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                Close();
                return;
            }

            LoadSuppliers();
            LoadProducts();
            LoadHistory();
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
            Height = 90,
            BackColor = Color.White,
            Padding = new Padding(20, 12, 20, 8)
        };

        header.Controls.Add(new Label
        {
            Text = "QUẢN LÝ NHẬP HÀNG",
            AutoSize = true,
            Font = AppTheme.Heading,
            ForeColor = AppTheme.GreenDark,
            Location = new Point(20, 10)
        });

     
        tabs.Dock = DockStyle.Fill;
        tabs.Font = AppTheme.Body;
        tabs.Padding = new Point(12, 6);

        var tabCreate = new TabPage("Lập phiếu nhập")
        {
            BackColor = AppTheme.Canvas,
            Padding = new Padding(12)
        };
        var tabOrders = new TabPage("Đơn đặt hàng")
        {
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0)
        };
        var tabHistory = new TabPage("Lịch sử nhập hàng")
        {
            BackColor = AppTheme.Canvas,
            Padding = new Padding(12)
        };

        BuildCreateTab(tabCreate);
        BuildPurchaseOrderTab(tabOrders);
        BuildHistoryTab(tabHistory);

        tabs.TabPages.Add(tabOrders);
        tabs.TabPages.Add(tabCreate);
        tabs.TabPages.Add(tabHistory);

        Controls.Add(tabs);
        Controls.Add(header);
    }
    private void BuildPurchaseOrderTab(TabPage tab)
    {
        frmDonDatHang = new FrmDonDatHang(currentUser)
        {
            TopLevel = false,
            FormBorderStyle = FormBorderStyle.None,
            Dock = DockStyle.Fill
        };

        tab.Controls.Add(frmDonDatHang);
        frmDonDatHang.Show();
    }
    private void BuildCreateTab(TabPage tab)
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            BackColor = AppTheme.Canvas,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 105));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 45));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));

        tab.Controls.Add(root);

        // Thông tin phiếu nhập
        var info = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 2,
            BackColor = Color.White,
            Padding = new Padding(10),
            Margin = new Padding(0, 0, 0, 6)
        };

        for (int i = 0; i < 4; i++)
            info.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 25));

        info.RowStyles.Add(new RowStyle(SizeType.Absolute, 23));
        info.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        cboNhaCungCap.DropDownStyle = ComboBoxStyle.DropDownList;
        AddInfoField(info, "Nhà cung cấp", cboNhaCungCap, 0, 0);

        txtSoChungTu.MaxLength = 50;
        AddInfoField(info, "Số chứng từ nhà cung cấp", txtSoChungTu, 1, 0);

        txtGhiChu.MaxLength = 255;
        AddInfoField(info, "Ghi chú", txtGhiChu, 2, 0);

        var employeeLabel = new Label
        {
            Text = "Nhân viên lập: " + currentUser.HoTen,
            Dock = DockStyle.Fill,
            ForeColor = AppTheme.GreenDark,
            Font = AppTheme.SubHeading,
            TextAlign = ContentAlignment.MiddleLeft
        };

        info.Controls.Add(employeeLabel, 3, 0);
        info.SetRowSpan(employeeLabel, 2);

        root.Controls.Add(info, 0, 0);

        // Thanh công cụ
        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas,
            WrapContents = false,
            Padding = new Padding(0, 4, 0, 4),
            Margin = Padding.Empty
        };
        // Hình thức nhập hàng
        var lblHinhThuc = new Label
        {
            Text = "Hình thức:",
            AutoSize = true,
            ForeColor = AppTheme.Ink,
            Margin = new Padding(5, 9, 3, 0)
        };

        cboHinhThucNhap.DropDownStyle = ComboBoxStyle.DropDownList;
        cboHinhThucNhap.Width = 155;
        cboHinhThucNhap.Margin = new Padding(3, 2, 8, 2);

        cboHinhThucNhap.Items.AddRange(new object[]
        {
    "Nhập trực tiếp",
    "Theo đơn đặt hàng"
        });

        cboHinhThucNhap.SelectedIndex = 0;
        cboHinhThucNhap.SelectedIndexChanged += (_, _) =>
        {
            bool theoDonDatHang = cboHinhThucNhap.SelectedIndex == 1;
            btnAddRow.Enabled = !theoDonDatHang;
            orderRemainingQuantities.Clear();
            cboDonDatHang.Enabled = theoDonDatHang;
            cboNhaCungCap.Enabled = !theoDonDatHang;

            dgvItems.Rows.Clear();
            UpdateTotal();

            if (theoDonDatHang)
            {
                LoadPurchaseOrders();
            }
            else
            {
                cboDonDatHang.DataSource = null;
                LoadProducts();
            }
        };
        // Đơn đặt hàng
        var lblDonDatHang = new Label
        {
            Text = "Đơn đặt hàng:",
            AutoSize = true,
            ForeColor = AppTheme.Ink,
            Margin = new Padding(3, 9, 3, 0)
        };

        cboDonDatHang.DropDownStyle = ComboBoxStyle.DropDownList;
        cboDonDatHang.Width = 190;
        cboDonDatHang.Enabled = false;
        cboDonDatHang.Margin = new Padding(3, 2, 8, 2);
        cboDonDatHang.SelectedIndexChanged += (_, _) =>
        {
            if (cboHinhThucNhap.SelectedIndex == 1 &&
                cboDonDatHang.SelectedValue != null &&
                int.TryParse(
                    cboDonDatHang.SelectedValue.ToString(),
                    out int maDonDatHang))
            {
                LoadPurchaseOrderDetails(maDonDatHang);
            }
        };
        toolbar.Controls.Add(lblHinhThuc);
        toolbar.Controls.Add(cboHinhThucNhap);
        toolbar.Controls.Add(lblDonDatHang);
        toolbar.Controls.Add(cboDonDatHang);
        btnAddRow = AppTheme.MakeButton(
            "＋ Thêm dòng",
            AppTheme.GreenLight,
            AppTheme.GreenDark,
            120);

        btnAddRow.Click += (_, _) => AddItemRow();
        toolbar.Controls.Add(btnAddRow);

        btnRemoveRow = AppTheme.MakeButton(
            "Xóa dòng",
            Color.FromArgb(235, 239, 235),
            AppTheme.Ink,
            105);

        btnRemoveRow.Click += (_, _) => RemoveItemRow();
        toolbar.Controls.Add(btnRemoveRow);

        btnRefresh = AppTheme.MakeButton(
            "↻ Tải lại",
            Color.FromArgb(235, 239, 235),
            AppTheme.Ink,
            135);

        btnRefresh.Click += (_, _) =>
        {
            LoadSuppliers();
            LoadProducts();

            if (cboHinhThucNhap.SelectedIndex == 1)
            {
                LoadPurchaseOrders();
            }
        };

        toolbar.Controls.Add(btnRefresh);

        root.Controls.Add(toolbar, 0, 1);

        // Bảng hàng nhập
        dgvItems.Dock = DockStyle.Fill;
        dgvItems.AllowUserToAddRows = false;
        dgvItems.AllowUserToDeleteRows = false;
        dgvItems.MultiSelect = false;
        dgvItems.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        dgvItems.AutoGenerateColumns = false;
        dgvItems.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;

        AppTheme.StyleGrid(dgvItems);

        dgvItems.DataError += (_, e) =>
        {
            e.ThrowException = false;

            MessageBox.Show(
                "Dữ liệu nhập không hợp lệ. Vui lòng kiểm tra lại.",
                "Kiểm tra dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        };

        dgvItems.CellValueChanged += (_, e) =>
        {
            if (e.RowIndex >= 0)
                UpdateTotal();
        };

        dgvItems.RowsRemoved += (_, _) => UpdateTotal();
        dgvItems.CellValidating += DgvItems_CellValidating;
        dgvItems.CellValidated += DgvItems_CellValidated;
        dgvItems.EditingControlShowing += DgvItems_EditingControlShowing;

        root.Controls.Add(dgvItems, 0, 2);

        // Tổng tiền và nút lưu
        var footer = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Padding = new Padding(10)
        };

        lblTotal.Text = "Tổng tiền nhập: 0";
        lblTotal.AutoSize = true;
        lblTotal.Font = AppTheme.SubHeading;
        lblTotal.ForeColor = AppTheme.GreenDark;
        lblTotal.Location = new Point(10, 20);

        btnSave = AppTheme.MakeButton(
            "Lưu phiếu nhập",
            AppTheme.Green,
            Color.White,
            160);

        btnSave.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnSave.Click += (_, _) => SaveReceipt();

        footer.Controls.Add(lblTotal);
        footer.Controls.Add(btnSave);

        footer.Resize += (_, _) =>
        {
            btnSave.Left = footer.ClientSize.Width -
                           btnSave.Width - 10;
        };

        root.Controls.Add(footer, 0, 3);

        ConfigureItemGrid();
    }

    private void AddInfoField(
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

        panel.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 23));

        panel.RowStyles.Add(
            new RowStyle(SizeType.Percent, 100));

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
        parent.SetRowSpan(panel, 2);
    }

    // ==========================================
    // CẤU HÌNH BẢNG HÀNG NHẬP
    // ==========================================

    private void ConfigureItemGrid()
    {
        dgvItems.Columns.Clear();

        var productColumn = new DataGridViewComboBoxColumn
        {
            Name = "ma_san_pham",
            HeaderText = "Sản phẩm",
            DataPropertyName = "ma_san_pham",
            DisplayMember = "ten_san_pham",
            ValueMember = "ma_san_pham",
            FlatStyle = FlatStyle.Flat,
            FillWeight = 25,
            MinimumWidth = 180
        };

        dgvItems.Columns.Add(productColumn);

        AddTextColumn(
            "so_luong_nhap",
            "Số lượng",
            11);

        AddTextColumn(
            "don_gia_nhap",
            "Đơn giá nhập",
            13);

        AddTextColumn(
            "ma_lo_ncc",
            "Mã lô NCC",
            14);

        AddTextColumn(
            "ngay_san_xuat",
            "Ngày sản xuất",
            13);

        AddTextColumn(
            "han_su_dung",
            "Hạn sử dụng",
            13);

        var amountColumn = new DataGridViewTextBoxColumn
        {
            Name = "thanh_tien",
            HeaderText = "Thành tiền",
            ReadOnly = true,
            FillWeight = 14
        };

        dgvItems.Columns.Add(amountColumn);
    }

    private void AddTextColumn(
        string name,
        string title,
        float fill)
    {
        dgvItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = name,
            HeaderText = title,
            FillWeight = fill,
            SortMode = DataGridViewColumnSortMode.NotSortable
        });
    }

    private void AddItemRow()
    {
        if (products == null || products.Rows.Count == 0)
        {
            MessageBox.Show(
                "Không có sản phẩm đang bán để nhập hàng.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return;
        }

        int index = dgvItems.Rows.Add();

        var row = dgvItems.Rows[index];

        row.Cells["ma_san_pham"].Value =
            Convert.ToInt32(products.Rows[0]["ma_san_pham"]);

        row.Cells["so_luong_nhap"].Value = "1";
        row.Cells["don_gia_nhap"].Value = "0";
        row.Cells["ma_lo_ncc"].Value = "";
        row.Cells["ngay_san_xuat"].Value = "";
        row.Cells["han_su_dung"].Value = "";
        row.Cells["thanh_tien"].Value = "0";

        UpdateTotal();

        dgvItems.CurrentCell = row.Cells["ma_san_pham"];
    }

    private void RemoveItemRow()
    {
        if (dgvItems.CurrentRow == null)
            return;

        dgvItems.Rows.Remove(dgvItems.CurrentRow);
        UpdateTotal();
    }


    private void DgvItems_CellValidating(
        object? sender,
        DataGridViewCellValidatingEventArgs e)
    {
        if (e.RowIndex < 0)
            return;

        string column = dgvItems.Columns[e.ColumnIndex].Name;

        string value =
            Convert.ToString(e.FormattedValue)?.Trim() ?? "";

        if (column == "so_luong_nhap")
        {
            if (!decimal.TryParse(
                    value,
                    NumberStyles.Number,
                    CultureInfo.CurrentCulture,
                    out decimal quantity)
                || quantity <= 0
                || decimal.Round(quantity, 3) != quantity)
            {
                e.Cancel = true;

                MessageBox.Show(
                    "Số lượng phải lớn hơn 0 và tối đa 3 chữ số thập phân.",
                    "Dữ liệu không hợp lệ",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return;
            }

            if (cboHinhThucNhap.SelectedIndex == 1)
            {
                int maSanPham = Convert.ToInt32(
                    dgvItems.Rows[e.RowIndex].Cells["ma_san_pham"].Value);

                if (orderRemainingQuantities.TryGetValue(
                        maSanPham,
                        out decimal soLuongCon)
                    && quantity > soLuongCon)
                {
                    e.Cancel = true;

                    MessageBox.Show(
                        $"Sản phẩm này chỉ còn được phép nhận {soLuongCon:N3}.",
                        "Vượt số lượng đặt hàng",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }
        }

        if (column == "don_gia_nhap")
        {
            if (!decimal.TryParse(
                    value,
                    NumberStyles.Number,
                    CultureInfo.CurrentCulture,
                    out decimal price)
                || price < 0
                || decimal.Round(price, 2) != price)
            {
                e.Cancel = true;

                MessageBox.Show(
                    "Đơn giá phải không âm và tối đa 2 chữ số thập phân.",
                    "Dữ liệu không hợp lệ",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        if (column == "ngay_san_xuat" ||
            column == "han_su_dung")
        {
            if (!string.IsNullOrWhiteSpace(value))
            {
                string[] formats =
                {
                "dd/MM/yyyy",
                "d/M/yyyy",
                "yyyy-MM-dd"
            };

                if (!DateTime.TryParseExact(
                    value,
                    formats,
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.None,
                    out _))
                {
                    e.Cancel = true;

                    MessageBox.Show(
                        "Ngày không hợp lệ. Vui lòng nhập theo định dạng dd/MM/yyyy.\nVí dụ: 05/03/2026",
                        "Dữ liệu không hợp lệ",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }
        }
    }

    private void DgvItems_CellValidated(
        object? sender,
        DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0)
            return;

        string column = dgvItems.Columns[e.ColumnIndex].Name;

        if (column != "ngay_san_xuat" &&
            column != "han_su_dung")
            return;

        string value =
            Convert.ToString(
                dgvItems.Rows[e.RowIndex].Cells[e.ColumnIndex].Value
            )?.Trim() ?? "";

        if (string.IsNullOrWhiteSpace(value))
            return;

        string[] formats =
        {
        "dd/MM/yyyy",
        "d/M/yyyy",
        "yyyy-MM-dd"
    };

        if (DateTime.TryParseExact(
            value,
            formats,
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            out DateTime date))
        {
            dgvItems.Rows[e.RowIndex].Cells[e.ColumnIndex].Value =
                date.ToString("dd/MM/yyyy");
        }
    }


    // ==========================================
    // TÍNH TỔNG TIỀN
    // ==========================================

    private void UpdateTotal()
    {
        decimal total = 0;

        foreach (DataGridViewRow row in dgvItems.Rows)
        {
            if (decimal.TryParse(
                    Convert.ToString(row.Cells["so_luong_nhap"].Value),
                    NumberStyles.Number,
                    CultureInfo.CurrentCulture,
                    out decimal quantity)
                &&
                decimal.TryParse(
                    Convert.ToString(row.Cells["don_gia_nhap"].Value),
                    NumberStyles.Number,
                    CultureInfo.CurrentCulture,
                    out decimal price))
            {
                decimal amount = quantity * price;
                total += amount;

                row.Cells["thanh_tien"].Value =
                    amount.ToString("N0");
            }
            else
            {
                row.Cells["thanh_tien"].Value = "0";
            }
        }

        lblTotal.Text =
            "Tổng tiền nhập: " + total.ToString("N0");
    }

    // ==========================================
    // TẢI NHÀ CUNG CẤP
    // ==========================================

    private void LoadSuppliers()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
                SELECT ma_ncc, ten_ncc
                FROM NHA_CUNG_CAP
                ORDER BY ten_ncc;";

            using var adapter = new SqlDataAdapter(sql, connection);

            var table = new DataTable();
            adapter.Fill(table);

            cboNhaCungCap.DataSource = null;
            cboNhaCungCap.DisplayMember = "ten_ncc";
            cboNhaCungCap.ValueMember = "ma_ncc";
            cboNhaCungCap.DataSource = table;

            if (table.Rows.Count > 0)
                cboNhaCungCap.SelectedIndex = 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được danh sách nhà cung cấp:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
    // ==========================================
    // TẢI DANH SÁCH ĐƠN ĐẶT HÀNG CHỜ NHẬN
    // ==========================================

    private void LoadPurchaseOrders()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
            SELECT
                ddh.ma_don_dat_hang,
                CONCAT(
                    N'Đơn #', ddh.ma_don_dat_hang,
                    N' - ', ncc.ten_ncc,
                    N' - ', ddh.trang_thai
                ) AS ten_hien_thi
            FROM DON_DAT_HANG ddh
            INNER JOIN NHA_CUNG_CAP ncc
                ON ddh.ma_ncc = ncc.ma_ncc
            WHERE ddh.trang_thai IN ('DaDatHang', 'DangGiao')
              AND EXISTS (
                    SELECT 1
                    FROM CHI_TIET_DON_DAT_HANG ct
                    WHERE ct.ma_don_dat_hang = ddh.ma_don_dat_hang
                      AND ct.so_luong_dat > COALESCE((
                            SELECT SUM(ctpn.so_luong_thuc_nhan)
                            FROM PHIEU_NHAP pn
                            INNER JOIN CHI_TIET_PHIEU_NHAP ctpn
                                ON pn.ma_phieu_nhap = ctpn.ma_phieu_nhap
                            WHERE pn.ma_don_dat_hang = ddh.ma_don_dat_hang
                              AND pn.trang_thai = 'DaNhap'
                              AND ctpn.ma_san_pham = ct.ma_san_pham
                      ), 0)
              )
            ORDER BY ddh.ma_don_dat_hang DESC;";

            using var adapter = new SqlDataAdapter(sql, connection);
            var table = new DataTable();
            adapter.Fill(table);

            cboDonDatHang.DataSource = null;
            cboDonDatHang.DisplayMember = "ten_hien_thi";
            cboDonDatHang.ValueMember = "ma_don_dat_hang";
            cboDonDatHang.DataSource = table;

            if (table.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Không có đơn đặt hàng nào đang chờ nhận hoặc nhận chưa đủ.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được danh sách đơn đặt hàng:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
    // ==========================================
    // TẢI CHI TIẾT ĐƠN ĐẶT HÀNG
    // ==========================================

    private void LoadPurchaseOrderDetails(int maDonDatHang)
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
            SELECT
                ddh.ma_ncc,
                ct.ma_san_pham,
                sp.ten_san_pham,
                ct.so_luong_dat,
                ct.don_gia_dat,
                ct.so_luong_dat - COALESCE((
                    SELECT SUM(ctpn.so_luong_thuc_nhan)
                    FROM PHIEU_NHAP pn
                    INNER JOIN CHI_TIET_PHIEU_NHAP ctpn
                        ON pn.ma_phieu_nhap = ctpn.ma_phieu_nhap
                    WHERE pn.ma_don_dat_hang = ddh.ma_don_dat_hang
                      AND pn.trang_thai = 'DaNhap'
                      AND ctpn.ma_san_pham = ct.ma_san_pham
                ), 0) AS so_luong_con_phai_nhan
            FROM DON_DAT_HANG ddh
            INNER JOIN CHI_TIET_DON_DAT_HANG ct
                ON ddh.ma_don_dat_hang = ct.ma_don_dat_hang
            INNER JOIN SAN_PHAM sp
                ON ct.ma_san_pham = sp.ma_san_pham
            WHERE ddh.ma_don_dat_hang = @ma_don_dat_hang
              AND ct.so_luong_dat > COALESCE((
                    SELECT SUM(ctpn.so_luong_thuc_nhan)
                    FROM PHIEU_NHAP pn
                    INNER JOIN CHI_TIET_PHIEU_NHAP ctpn
                        ON pn.ma_phieu_nhap = ctpn.ma_phieu_nhap
                    WHERE pn.ma_don_dat_hang = ddh.ma_don_dat_hang
                      AND pn.trang_thai = 'DaNhap'
                      AND ctpn.ma_san_pham = ct.ma_san_pham
              ), 0)
            ORDER BY sp.ten_san_pham;";

            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add(
                "@ma_don_dat_hang",
                SqlDbType.Int).Value = maDonDatHang;

            var table = new DataTable();

            using (var adapter = new SqlDataAdapter(command))
            {
                adapter.Fill(table);
            }

            if (table.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Đơn đặt hàng không còn sản phẩm cần nhận.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            // Tự động chọn nhà cung cấp
            int maNcc = Convert.ToInt32(table.Rows[0]["ma_ncc"]);
            cboNhaCungCap.SelectedValue = maNcc;
            orderRemainingQuantities.Clear();

            foreach (DataRow orderRow in table.Rows)
            {
                int maSanPham = Convert.ToInt32(orderRow["ma_san_pham"]);
                decimal soLuongCon = Convert.ToDecimal(
                    orderRow["so_luong_con_phai_nhan"]);

                orderRemainingQuantities[maSanPham] = soLuongCon;
            }
            // Giới hạn danh sách sản phẩm theo đơn đặt hàng
            var orderProducts = products!.Clone();

            foreach (DataRow orderRow in table.Rows)
            {
                int maSanPham = Convert.ToInt32(orderRow["ma_san_pham"]);

                DataRow? productRow = products.AsEnumerable()
                    .FirstOrDefault(p =>
                        Convert.ToInt32(p["ma_san_pham"]) == maSanPham);

                if (productRow != null)
                    orderProducts.ImportRow(productRow);
            }

            var productColumn =
                (DataGridViewComboBoxColumn)dgvItems.Columns["ma_san_pham"]!;

            productColumn.DataSource = orderProducts;

            dgvItems.Rows.Clear();

            foreach (DataRow orderRow in table.Rows)
            {
                int index = dgvItems.Rows.Add();
                DataGridViewRow gridRow = dgvItems.Rows[index];

                decimal quantity = Convert.ToDecimal(
                    orderRow["so_luong_con_phai_nhan"]);

                decimal price = Convert.ToDecimal(
                    orderRow["don_gia_dat"]);

                gridRow.Cells["ma_san_pham"].Value =
                    Convert.ToInt32(orderRow["ma_san_pham"]);

                gridRow.Cells["so_luong_nhap"].Value =
                    quantity.ToString("0.###");

                gridRow.Cells["don_gia_nhap"].Value =
                    price.ToString("0.00");

                gridRow.Cells["ma_lo_ncc"].Value = "";
                gridRow.Cells["ngay_san_xuat"].Value = "";
                gridRow.Cells["han_su_dung"].Value = "";
            }

            UpdateTotal();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được chi tiết đơn đặt hàng:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
    // ==========================================
    // TẢI SẢN PHẨM
    // ==========================================

    private void LoadProducts()
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
                SELECT
                    ma_san_pham,
                    sku,
                    ten_san_pham
                FROM SAN_PHAM
                WHERE trang_thai = 'DangBan'
                ORDER BY ten_san_pham;";

            using var adapter = new SqlDataAdapter(sql, connection);

            products = new DataTable();
            adapter.Fill(products);

            var column =
                (DataGridViewComboBoxColumn)dgvItems.Columns["ma_san_pham"]!;

            column.DataSource = products;
            column.DisplayMember = "ten_san_pham";
            column.ValueMember = "ma_san_pham";

            dgvItems.Rows.Clear();

            UpdateTotal();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được danh sách sản phẩm:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // ==========================================
    // KIỂM TRA VÀ LẬP PHIẾU NHẬP
    // ==========================================

    private void SaveReceipt()
    {
        try
        {
            dgvItems.EndEdit();

            if (cboNhaCungCap.SelectedValue == null ||
                !int.TryParse(
                    cboNhaCungCap.SelectedValue.ToString(),
                    out int maNcc))
            {
                MessageBox.Show(
                    "Vui lòng chọn nhà cung cấp.",
                    "Thiếu dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            string soChungTu = txtSoChungTu.Text.Trim();
            string ghiChu = txtGhiChu.Text.Trim();

            if (soChungTu.Length > 50 || ghiChu.Length > 255)
            {
                MessageBox.Show("Thông tin phiếu nhập vượt quá độ dài cho phép.");
                return;
            }

            if (dgvItems.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Phiếu nhập phải có ít nhất một dòng hàng.",
                    "Thiếu dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            // Tạo TVP đúng thứ tự và kiểu dữ liệu SQL.
            var tvp = new DataTable();

            tvp.Columns.Add("ma_san_pham", typeof(int));
            tvp.Columns.Add("so_luong_nhap", typeof(decimal));
            tvp.Columns.Add("don_gia_nhap", typeof(decimal));
            tvp.Columns.Add("ma_lo_ncc", typeof(string));
            tvp.Columns.Add("ngay_san_xuat", typeof(DateTime));
            tvp.Columns.Add("han_su_dung", typeof(DateTime));

            foreach (DataGridViewRow row in dgvItems.Rows)
            {
                if (row.IsNewRow)
                    continue;

                if (!int.TryParse(
                    Convert.ToString(row.Cells["ma_san_pham"].Value),
                    out int maSanPham))
                {
                    throw new Exception("Vui lòng chọn sản phẩm cho tất cả các dòng.");
                }

                if (!decimal.TryParse(
                    Convert.ToString(row.Cells["so_luong_nhap"].Value),
                    NumberStyles.Number,
                    CultureInfo.CurrentCulture,
                    out decimal quantity)
                    || quantity <= 0
                    || decimal.Round(quantity, 3) != quantity)
                {
                    throw new Exception("Số lượng nhập không hợp lệ.");
                }

                if (!decimal.TryParse(
                    Convert.ToString(row.Cells["don_gia_nhap"].Value),
                    NumberStyles.Number,
                    CultureInfo.CurrentCulture,
                    out decimal price)
                    || price < 0
                    || decimal.Round(price, 2) != price)
                {
                    throw new Exception("Đơn giá nhập không hợp lệ.");
                }

                string maLoNcc =
                    Convert.ToString(row.Cells["ma_lo_ncc"].Value)?.Trim() ?? "";

                if (maLoNcc.Length > 50)
                    throw new Exception("Mã lô nhà cung cấp không được vượt quá 50 ký tự.");

                DateTime? ngaySanXuat = ParseOptionalDate(
                    row.Cells["ngay_san_xuat"].Value,
                    "Ngày sản xuất");

                DateTime? hanSuDung = ParseOptionalDate(
                    row.Cells["han_su_dung"].Value,
                    "Hạn sử dụng");

                if (ngaySanXuat.HasValue &&
                    hanSuDung.HasValue &&
                    hanSuDung.Value < ngaySanXuat.Value)
                {
                    throw new Exception(
                        "Hạn sử dụng không được trước ngày sản xuất.");
                }

                tvp.Rows.Add(
                    maSanPham,
                    quantity,
                    price,
                    string.IsNullOrWhiteSpace(maLoNcc)
                        ? DBNull.Value
                        : maLoNcc,
                    ngaySanXuat.HasValue
                        ? ngaySanXuat.Value
                        : DBNull.Value,
                    hanSuDung.HasValue
                        ? hanSuDung.Value
                        : DBNull.Value);
            }

            if (tvp.Rows.Count == 0)
                throw new Exception("Phiếu nhập chưa có dòng hàng hợp lệ.");

            // Tổng tiền dự kiến
            decimal total = 0;

            foreach (DataRow row in tvp.Rows)
            {
                total += Convert.ToDecimal(row["so_luong_nhap"]) *
                         Convert.ToDecimal(row["don_gia_nhap"]);
            }

            DialogResult confirm = MessageBox.Show(
                $"Nhà cung cấp: {cboNhaCungCap.Text}\n" +
                $"Số dòng lô hàng: {tvp.Rows.Count}\n" +
                $"Tổng tiền nhập: {total:N0}\n\n" +
                "Bạn có chắc chắn muốn lập phiếu nhập?",
                "Xác nhận nhập hàng",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes)
                return;

            object maDonDatHang = DBNull.Value;

            if (cboHinhThucNhap.SelectedIndex == 1)
            {
                if (cboDonDatHang.SelectedIndex < 0 ||
                    cboDonDatHang.SelectedValue == null ||
                    !int.TryParse(
                        Convert.ToString(cboDonDatHang.SelectedValue),
                        out int idDonDatHang))
                {
                    MessageBox.Show(
                        "Vui lòng chọn một đơn đặt hàng hợp lệ.",
                        "Thiếu thông tin",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                maDonDatHang = idDonDatHang;
            }

            using var connection = Database.GetConnection();
            connection.Open();

            using var command = new SqlCommand(
                "dbo.sp_NhapHang",
                connection);

            command.CommandType = CommandType.StoredProcedure;

            command.Parameters.Add(
                "@ma_nhan_vien",
                SqlDbType.Int).Value = currentUser.MaNhanVien;

            command.Parameters.Add(
                "@ma_ncc",
                SqlDbType.Int).Value = maNcc;

            command.Parameters.Add("@ma_don_dat_hang", SqlDbType.Int).Value = maDonDatHang;

            command.Parameters.Add(
                "@so_chung_tu_ncc",
                SqlDbType.VarChar,
                50).Value = string.IsNullOrWhiteSpace(soChungTu)
                    ? DBNull.Value
                    : soChungTu;

            command.Parameters.Add(
                "@ghi_chu",
                SqlDbType.NVarChar,
                255).Value = string.IsNullOrWhiteSpace(ghiChu)
                    ? DBNull.Value
                    : ghiChu;

            var parameter = command.Parameters.Add(
                "@ChiTiet",
                SqlDbType.Structured);

            parameter.TypeName = "dbo.TVP_LoHangNhap";
            parameter.Value = tvp;

            using var reader = command.ExecuteReader();

            if (reader.Read())
            {
                int maPhieuNhap = Convert.ToInt32(
                    reader["ma_phieu_nhap"]);

                string message =
                    Convert.ToString(reader["ket_qua"]) ??
                    "Nhập hàng thành công.";

                MessageBox.Show(
                    $"Mã phiếu nhập: {maPhieuNhap}\n\n{message}",
                    "Nhập hàng thành công",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }

            ClearReceipt();
            LoadHistory();

            tabs.SelectedIndex = 2;
        }
        catch (SqlException ex)
        {
            MessageBox.Show(
                "SQL Server từ chối lập phiếu nhập:\n" + ex.Message,
                "Lỗi nghiệp vụ",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể lập phiếu nhập:\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    private DateTime? ParseOptionalDate(
        object? value,
        string fieldName)
    {
        string text = Convert.ToString(value)?.Trim() ?? "";

        if (string.IsNullOrWhiteSpace(text))
            return null;

        if (DateTime.TryParseExact(
            text,
            new[] { "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd" },
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            out DateTime date))
        {
            return date.Date;
        }

        throw new Exception(
            $"{fieldName} không hợp lệ. Định dạng yêu cầu: dd/MM/yyyy.");
    }

    private void ClearReceipt()
    {
        // Xóa thông tin phiếu
        txtSoChungTu.Clear();
        txtGhiChu.Clear();

        // Xóa dữ liệu và giới hạn của đơn đặt hàng cũ
        dgvItems.Rows.Clear();
        orderRemainingQuantities.Clear();

        // Trở về hình thức nhập trực tiếp
        if (cboHinhThucNhap.SelectedIndex != 0)
            cboHinhThucNhap.SelectedIndex = 0;

        // Xóa lựa chọn đơn đặt hàng
        cboDonDatHang.DataSource = null;
        cboDonDatHang.Enabled = false;

        // Cho phép chọn lại nhà cung cấp
        cboNhaCungCap.Enabled = true;

        if (cboNhaCungCap.Items.Count > 0)
            cboNhaCungCap.SelectedIndex = 0;

        // Khôi phục toàn bộ danh sách sản phẩm
        LoadProducts();

        // Khôi phục nút thêm dòng
        btnAddRow.Enabled = true;

        UpdateTotal();
    }

    // ==========================================
    // LỊCH SỬ NHẬP HÀNG
    // ==========================================

    private void BuildHistoryTab(TabPage tab)
    {
        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 230,
            BackColor = AppTheme.Canvas,
            BorderStyle = BorderStyle.None
        };

        var topPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Canvas
        };

        lblHistoryTitle.Text = "DANH SÁCH PHIẾU NHẬP";
        lblHistoryTitle.Dock = DockStyle.Top;
        lblHistoryTitle.Height = 32;
        lblHistoryTitle.Font = AppTheme.SubHeading;
        lblHistoryTitle.ForeColor = AppTheme.GreenDark;
        var printToolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 42,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            BackColor = AppTheme.Canvas,
            Padding = new Padding(0, 4, 0, 4)
        };

        btnPreviewPrint.Text = "Xem trước khi in";
        btnPreviewPrint.Width = 145;
        btnPreviewPrint.Height = 32;

        btnPreviewPrint.Click += (_, _) => PreviewReceipt();

        btnPrint.Text = "In phiếu";
        btnPrint.Width = 100;
        btnPrint.Height = 32;

        btnPrint.Click += (_, _) => PrintReceipt();

        printToolbar.Controls.Add(btnPreviewPrint);
        printToolbar.Controls.Add(btnPrint);

        dgvHistory.Dock = DockStyle.Fill;
        dgvHistory.ReadOnly = true;
        dgvHistory.AllowUserToAddRows = false;
        dgvHistory.AllowUserToDeleteRows = false;
        dgvHistory.MultiSelect = false;
        dgvHistory.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        dgvHistory.AutoGenerateColumns = true;

        AppTheme.StyleGrid(dgvHistory);

        dgvHistory.SelectionChanged += (_, _) =>
        {
            if (dgvHistory.CurrentRow?.Cells["ma_phieu_nhap"].Value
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
            Text = "CHI TIẾT LÔ HÀNG ĐÃ NHẬP",
            Dock = DockStyle.Top,
            Height = 32,
            Font = AppTheme.SubHeading,
            ForeColor = AppTheme.GreenDark
        };

        dgvDetails.Dock = DockStyle.Fill;
        dgvDetails.ReadOnly = true;
        dgvDetails.AllowUserToAddRows = false;
        dgvDetails.AllowUserToDeleteRows = false;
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
            SetHistoryColumn("ma_phieu_nhap", "Mã phiếu", 10);
            SetHistoryColumn("ngay_nhap", "Ngày nhập", 17);
            SetHistoryColumn("ten_ncc", "Nhà cung cấp", 24);
            SetHistoryColumn("ho_ten", "Nhân viên lập", 20);
            SetHistoryColumn("so_chung_tu_ncc", "Chứng từ NCC", 15);
            SetHistoryColumn("tong_tien", "Tổng tiền", 14);
            SetHistoryColumn("trang_thai", "Trạng thái", 12);

            if (dgvHistory.Columns.Contains("ngay_nhap"))
                dgvHistory.Columns["ngay_nhap"]!
                    .DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";

            if (dgvHistory.Columns.Contains("tong_tien"))
                dgvHistory.Columns["tong_tien"]!
                    .DefaultCellStyle.Format = "N0";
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
            SetDetailColumn("ma_lo_hang", "Mã lô", 8);
            SetDetailColumn("sku", "SKU", 10);
            SetDetailColumn("ten_san_pham", "Sản phẩm", 20);
            SetDetailColumn("ma_lo_ncc", "Mã lô NCC", 12);
            SetDetailColumn("so_luong_nhap", "Số lượng", 10);
            SetDetailColumn("don_gia_nhap", "Đơn giá", 12);
            SetDetailColumn("thanh_tien", "Thành tiền", 12);
            SetDetailColumn("ngay_san_xuat", "Ngày sản xuất", 10);
            SetDetailColumn("han_su_dung", "Hạn sử dụng", 10);

            if (dgvDetails.Columns.Contains("so_luong_nhap"))
                dgvDetails.Columns["so_luong_nhap"]!
                    .DefaultCellStyle.Format = "N3";

            foreach (string name in new[]
            {
    "don_gia_nhap",
    "thanh_tien"
})
            {
                if (dgvDetails.Columns.Contains(name))
                    dgvDetails.Columns[name]!
                        .DefaultCellStyle.Format = "N0";
            }

            foreach (string name in new[]
            {
                "ngay_san_xuat",
                "han_su_dung"
            })
            {
                if (dgvDetails.Columns.Contains(name))
                    dgvDetails.Columns[name]!
                        .DefaultCellStyle.Format = "dd/MM/yyyy";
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
                    pn.ma_phieu_nhap,
                    pn.ngay_nhap,
                    ncc.ten_ncc,
                    nv.ho_ten,
                    pn.so_chung_tu_ncc,
CASE pn.trang_thai
    WHEN 'DaNhap' THEN N'Đã nhập'
    WHEN 'ChoDuyet' THEN N'Chờ duyệt'
    WHEN 'DaDuyet' THEN N'Đã duyệt'
    WHEN 'DaHuy' THEN N'Đã hủy'
    ELSE pn.trang_thai
END AS trang_thai,
COALESCE(SUM(ct.thanh_tien), 0) AS tong_tien
                FROM PHIEU_NHAP pn
                INNER JOIN NHA_CUNG_CAP ncc
                    ON pn.ma_ncc = ncc.ma_ncc
                INNER JOIN NHAN_VIEN nv
                    ON pn.ma_nhan_vien = nv.ma_nhan_vien
                LEFT JOIN CHI_TIET_PHIEU_NHAP ct
                    ON pn.ma_phieu_nhap = ct.ma_phieu_nhap
                GROUP BY
                    pn.ma_phieu_nhap,
                    pn.ngay_nhap,
                    ncc.ten_ncc,
                    nv.ho_ten,
                    pn.so_chung_tu_ncc,
                    pn.trang_thai
                ORDER BY pn.ma_phieu_nhap DESC;";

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
                "Không tải được lịch sử nhập hàng:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void LoadDetails(int maPhieuNhap)
    {
        try
        {
            using var connection = Database.GetConnection();
            connection.Open();

            const string sql = @"
                SELECT
                    lh.ma_lo_hang,
                    sp.sku,
                    sp.ten_san_pham,
                    lh.ma_lo_ncc,
                    lh.so_luong_nhap,
                    ct.don_gia_nhap,
                    lh.so_luong_nhap * ct.don_gia_nhap AS thanh_tien,
                    lh.ngay_san_xuat,
                    lh.han_su_dung
                FROM LO_HANG lh
                INNER JOIN CHI_TIET_PHIEU_NHAP ct
                    ON lh.ma_chi_tiet_phieu_nhap =
                       ct.ma_chi_tiet_phieu_nhap
                INNER JOIN SAN_PHAM sp
                    ON lh.ma_san_pham = sp.ma_san_pham
                WHERE ct.ma_phieu_nhap = @ma_phieu_nhap
                ORDER BY lh.ma_lo_hang;";

            using var command = new SqlCommand(sql, connection);

            command.Parameters.Add(
                "@ma_phieu_nhap",
                SqlDbType.Int).Value = maPhieuNhap;

            using var adapter = new SqlDataAdapter(command);

            var table = new DataTable();
            adapter.Fill(table);

            dgvDetails.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được chi tiết phiếu nhập:\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private bool LoadPrintData()
    {
        if (dgvHistory.CurrentRow == null ||
            dgvHistory.CurrentRow.Cells["ma_phieu_nhap"].Value == null)
        {
            MessageBox.Show(
                "Vui lòng chọn phiếu nhập cần in.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            return false;
        }

        int maPhieuNhap = Convert.ToInt32(
            dgvHistory.CurrentRow.Cells["ma_phieu_nhap"].Value);

        using var connection = Database.GetConnection();
        connection.Open();

        const string sqlHeader = @"
        SELECT
            pn.ma_phieu_nhap,
            pn.ngay_nhap,
            pn.so_chung_tu_ncc,
            pn.trang_thai,
            pn.ghi_chu,
            ncc.ten_ncc,
            nv.ho_ten
        FROM PHIEU_NHAP pn
        INNER JOIN NHA_CUNG_CAP ncc
            ON pn.ma_ncc = ncc.ma_ncc
        INNER JOIN NHAN_VIEN nv
            ON pn.ma_nhan_vien = nv.ma_nhan_vien
        WHERE pn.ma_phieu_nhap = @ma_phieu_nhap;";

        using var cmdHeader = new SqlCommand(sqlHeader, connection);

        cmdHeader.Parameters.Add(
            "@ma_phieu_nhap",
            SqlDbType.Int).Value = maPhieuNhap;

        var headerTable = new DataTable();

        using (var adapter = new SqlDataAdapter(cmdHeader))
        {
            adapter.Fill(headerTable);
        }

        if (headerTable.Rows.Count == 0)
        {
            MessageBox.Show("Không tìm thấy thông tin phiếu nhập.");
            return false;
        }

        printHeader = headerTable.Rows[0];

        const string sqlDetails = @"
        SELECT
            lh.ma_lo_hang,
            lh.ma_lo_ncc,
            sp.sku,
            sp.ten_san_pham,
            lh.so_luong_nhap,
            ct.don_gia_nhap,
            lh.so_luong_nhap * ct.don_gia_nhap AS thanh_tien,
            lh.ngay_san_xuat,
            lh.han_su_dung
        FROM LO_HANG lh
        INNER JOIN CHI_TIET_PHIEU_NHAP ct
            ON lh.ma_chi_tiet_phieu_nhap =
               ct.ma_chi_tiet_phieu_nhap
        INNER JOIN SAN_PHAM sp
            ON lh.ma_san_pham = sp.ma_san_pham
        WHERE ct.ma_phieu_nhap = @ma_phieu_nhap
        ORDER BY lh.ma_lo_hang;";

        using var cmdDetails = new SqlCommand(sqlDetails, connection);

        cmdDetails.Parameters.Add(
            "@ma_phieu_nhap",
            SqlDbType.Int).Value = maPhieuNhap;

        printDetails = new DataTable();

        using (var adapter = new SqlDataAdapter(cmdDetails))
        {
            adapter.Fill(printDetails);
        }

        if (printDetails.Rows.Count == 0)
        {
            MessageBox.Show("Phiếu nhập không có chi tiết hàng hóa.");
            return false;
        }

        return true;
    }
    private void DgvItems_EditingControlShowing(
    object? sender,
    DataGridViewEditingControlShowingEventArgs e)
    {
        if (dgvItems.CurrentCell == null)
            return;

        string column = dgvItems.Columns[
            dgvItems.CurrentCell.ColumnIndex
        ].Name;

        if (column == "ngay_san_xuat" ||
            column == "han_su_dung")
        {
            if (e.Control is TextBox tb)
            {
                // Tránh đăng ký sự kiện nhiều lần
                tb.KeyPress -= DateColumn_KeyPress;
                tb.KeyPress += DateColumn_KeyPress;
            }
        }
    }

    private void DateColumn_KeyPress(object? sender, KeyPressEventArgs e)
    {
        // Cho phép phím điều khiển như Backspace
        if (char.IsControl(e.KeyChar))
            return;

        // Chỉ cho phép chữ số và dấu /
        if (!char.IsDigit(e.KeyChar) && e.KeyChar != '/')
            e.Handled = true;
    }
    private void PreviewReceipt()
    {
        if (!LoadPrintData())
            return;

        printPreviewDialog.Document = printDocument;
        printPreviewDialog.ShowDialog(this);
    }

    private void PrintReceipt()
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
        {
            e.HasMorePages = false;
            return;
        }

        Graphics g = e.Graphics;
        Rectangle bounds = e.MarginBounds;

        using Font storeFont = new("Arial", 13, FontStyle.Bold);
        using Font titleFont = new("Arial", 21, FontStyle.Bold);
        using Font headingFont = new("Arial", 11, FontStyle.Bold);
        using Font normalFont = new("Arial", 9);
        using Font boldFont = new("Arial", 9, FontStyle.Bold);
        using Font smallFont = new("Arial", 8);

        using Pen linePen = new(Color.FromArgb(120, 130, 120), 1);
        using Pen borderPen = new(Color.FromArgb(170, 180, 170), 1);

        using SolidBrush greenBrush =
            new(Color.FromArgb(23, 107, 53));

        using SolidBrush lightGreenBrush =
            new(Color.FromArgb(232, 243, 235));

        StringFormat center = new()
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center
        };

        StringFormat left = new()
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Center,
            Trimming = StringTrimming.EllipsisCharacter
        };

        StringFormat right = new()
        {
            Alignment = StringAlignment.Far,
            LineAlignment = StringAlignment.Center
        };

        StringFormat wrapCenter = new()
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center,
            FormatFlags = StringFormatFlags.LineLimit
        };

        StringFormat wrapLeft = new()
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Center,
            FormatFlags = StringFormatFlags.LineLimit
        };

        int x = bounds.Left;
        int y = bounds.Top;
        int width = bounds.Width;

        string GetValue(string column)
        {
            return printHeader.Table.Columns.Contains(column) &&
                   printHeader[column] != DBNull.Value
                ? Convert.ToString(printHeader[column]) ?? ""
                : "";
        }

        string maPhieu = GetValue("ma_phieu_nhap");
        string nhaCungCap = GetValue("ten_ncc");
        string nhanVien = GetValue("ho_ten");
        string chungTu = GetValue("so_chung_tu_ncc");
        string ghiChu = GetValue("ghi_chu");

        string ngayNhap = DateTime.TryParse(
            GetValue("ngay_nhap"),
            out DateTime date)
            ? date.ToString("dd/MM/yyyy HH:mm")
            : "";

        string TrangThaiTiengViet(string value)
        {
            return value switch
            {
                "DaNhap" => "Đã nhập",
                "ChoDuyet" => "Chờ duyệt",
                "DaHuy" => "Đã hủy",
                _ => value
            };
        }

        // =====================================
        // THÔNG TIN SIÊU THỊ
        // =====================================

        g.DrawString(
            "HƯNG LONG MINI MART",
            storeFont,
            greenBrush,
            x,
            y);

        y += 22;

        g.DrawString(
            "Số 24 phố Phú Gia, phường Phú Thượng, Thành phố Hà Nội",
            smallFont,
            Brushes.Black,
            x,
            y);

        y += 16;

        g.DrawString(
            "Điện thoại: 024 3975 7575  |  Email: hunglongminimart@gmail.com",
            smallFont,
            Brushes.Black,
            x,
            y);

        y += 28;

        g.DrawLine(linePen, x, y, x + width, y);

        y += 12;

        // =====================================
        // TIÊU ĐỀ PHIẾU
        // =====================================

        g.DrawString(
            "PHIẾU NHẬP HÀNG",
            titleFont,
            Brushes.Black,
            new RectangleF(x, y, width, 38),
            center);

        y += 45;

        g.DrawString(
            $"Mã phiếu: {maPhieu}",
            boldFont,
            Brushes.Black,
            x,
            y);

        g.DrawString(
            $"Ngày nhập: {ngayNhap}",
            normalFont,
            Brushes.Black,
            x + 250,
            y);

        y += 25;

        g.DrawString(
            $"Nhà cung cấp: {nhaCungCap}",
            normalFont,
            Brushes.Black,
            x,
            y);

        y += 22;

        g.DrawString(
            $"Số chứng từ nhà cung cấp: {chungTu}",
            normalFont,
            Brushes.Black,
            x,
            y);

        y += 22;

        g.DrawString(
            $"Người lập phiếu: {nhanVien}",
            normalFont,
            Brushes.Black,
            x,
            y);

        y += 22;

        if (!string.IsNullOrWhiteSpace(ghiChu))
        {
            g.DrawString(
                $"Ghi chú: {ghiChu}",
                normalFont,
                Brushes.Black,
                new RectangleF(x, y, width, 35),
                wrapLeft);

            y += 30;
        }

        y += 10;

        // =====================================
        // BẢNG CHI TIẾT HÀNG NHẬP
        // =====================================

        string[] headers =
        {
        "STT",
        "Mã sản phẩm",
        "Tên sản phẩm",
        "Mã lô",
        "Mã lô NCC",
        "Số lượng",
        "Đơn giá",
        "Thành tiền",
        "Ngày sản xuất",
        "Hạn sử dụng"
    };

        // Tỷ lệ độ rộng các cột
        int[] baseWidths =
        {
        35, 75, 170, 65, 75,
        65, 85, 95, 85, 85
    };

        int baseTotal = baseWidths.Sum();
        int[] columnWidths = new int[baseWidths.Length];

        int usedWidth = 0;

        for (int i = 0; i < baseWidths.Length; i++)
        {
            columnWidths[i] =
                (int)((double)baseWidths[i] / baseTotal * width);

            usedWidth += columnWidths[i];
        }

        // Bù phần sai lệch làm tròn vào cột cuối
        columnWidths[columnWidths.Length - 1] +=
            width - usedWidth;

        int headerHeight = 38;
        int rowHeight = 40;

        // Chừa chỗ cho tổng tiền và 3 chữ ký
        int bottomLimit = bounds.Bottom - 155;

        void DrawTableHeader()
        {
            int currentX = x;

            for (int i = 0; i < headers.Length; i++)
            {
                Rectangle rect = new(
                    currentX,
                    y,
                    columnWidths[i],
                    headerHeight);

                g.FillRectangle(lightGreenBrush, rect);
                g.DrawRectangle(borderPen, rect);

                g.DrawString(
                    headers[i],
                    boldFont,
                    greenBrush,
                    rect,
                    wrapCenter);

                currentX += columnWidths[i];
            }

            y += headerHeight;
        }

        DrawTableHeader();

        decimal tongTien = printDetails.AsEnumerable()
            .Sum(row => Convert.ToDecimal(row["thanh_tien"]));

        // =====================================
        // DỮ LIỆU TỪNG DÒNG
        // =====================================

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
            (printRowIndex + 1).ToString(),
            Convert.ToString(row["sku"]) ?? "",
            Convert.ToString(row["ten_san_pham"]) ?? "",
            Convert.ToString(row["ma_lo_hang"]) ?? "",
            Convert.ToString(row["ma_lo_ncc"]) ?? "",
            Convert.ToDecimal(row["so_luong_nhap"]).ToString("N3"),
            Convert.ToDecimal(row["don_gia_nhap"]).ToString("N0"),
            Convert.ToDecimal(row["thanh_tien"]).ToString("N0"),
            row["ngay_san_xuat"] == DBNull.Value
                ? ""
                : Convert.ToDateTime(row["ngay_san_xuat"])
                    .ToString("dd/MM/yyyy"),
            row["han_su_dung"] == DBNull.Value
                ? ""
                : Convert.ToDateTime(row["han_su_dung"])
                    .ToString("dd/MM/yyyy")
        };

            int currentX = x;

            for (int i = 0; i < values.Length; i++)
            {
                Rectangle rect = new(
                    currentX,
                    y,
                    columnWidths[i],
                    rowHeight);

                g.DrawRectangle(borderPen, rect);

                StringFormat format =
                    i == 2 ? wrapLeft : wrapCenter;

                g.DrawString(
                    values[i],
                    smallFont,
                    Brushes.Black,
                    Rectangle.Inflate(rect, -3, -2),
                    format);

                currentX += columnWidths[i];
            }

            y += rowHeight;
            printRowIndex++;
        }

        // =====================================
        // TỔNG TIỀN
        // =====================================

        y += 15;

        g.DrawString(
            $"TỔNG TIỀN NHẬP: {tongTien:N0} VNĐ",
            headingFont,
            greenBrush,
            new RectangleF(x, y, width, 28),
            right);

        // =====================================
        // BA VỊ TRÍ CHỮ KÝ
        // =====================================

        y += 55;

        int signatureWidth = width / 3;

        string[] signatureTitles =
        {
        "Người lập phiếu",
        "Người giao hàng",
        "Quản lý siêu thị"
    };

        for (int i = 0; i < 3; i++)
        {
            RectangleF signatureRect = new(
                x + i * signatureWidth,
                y,
                signatureWidth,
                22);

            g.DrawString(
                signatureTitles[i],
                boldFont,
                Brushes.Black,
                signatureRect,
                center);

            g.DrawString(
                "(Ký, ghi rõ họ tên)",
                smallFont,
                Brushes.Black,
                new RectangleF(
                    signatureRect.X,
                    y + 22,
                    signatureWidth,
                    20),
                center);
        }

        e.HasMorePages = false;
    }



}
