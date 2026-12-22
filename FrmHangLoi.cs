
using System.Data;
using System.Drawing;
using Microsoft.Data.SqlClient;
using System.Drawing.Printing;

namespace QuanLySieuThi;

public class FrmHangLoi : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly TabControl tabs = new();

    // Lập biên bản
    private readonly ComboBox cboReceipt = new();
    private readonly DataGridView dgvReceiptDetails = new();
    private readonly Button btnLoadReceipt = new();
    private readonly Button btnCreateReport = new();

    // Quản lý biên bản
    private readonly DataGridView dgvReports = new();
    private readonly DataGridView dgvDetails = new();
    private readonly Button btnRefreshReports = new();
    private readonly Button btnApprove = new();
    private readonly Button btnCancel = new();
    private readonly Button btnKeep = new();
    private readonly Button btnDiscard = new();
    private readonly Button btnCreateReturn = new();
    private readonly Button btnSupplierConfirmation = new();
    private readonly Button btnPrintReport = new();
    // Trả nhà cung cấp
    private readonly DataGridView dgvReturns = new();
    private readonly DataGridView dgvReturnDetails = new();
    private readonly Button btnRefreshReturns = new();
    private readonly Button btnConfirmReturn = new();
    private readonly Button btnPrintReturn = new();
    // In phiếu trả nhà cung cấp
    private readonly PrintDocument returnPrintDocument = new();
    private DataTable? printReturnDetails;
    private string printReturnCode = "";
    private string printReturnReportCode = "";
    private string printReturnReceiptCode = "";
    private string printReturnSupplier = "";
    private string printReturnCreator = "";
    private string printReturnDate = "";
    private string printReturnReason = "";
    private int printReturnRowIndex;
    private readonly bool isAdmin;
    private readonly bool isWarehouse;
    // In biên bản hàng lỗi
    private readonly PrintDocument reportPrintDocument = new();
    private DataTable? printReportDetails;
    private string printReportCode = "";
    private string printReceiptCode = "";
    private string printSupplier = "";
    private string printCreator = "";
    private string printDate = "";
    private string printNote = "";
    private int printRowIndex;
    private int printPageNumber;
    private string printSupplierStatus = "";
    private string printSupplierRepresentative = "";
    private string printSupplierOpinion = "";
    private string printSupplierDate = "";
    private string printSupplierRecorder = "";
    private string printApprover = "";
    public FrmHangLoi(AuthenticatedUser user)
    {
        currentUser = user;

        isAdmin = currentUser.TenVaiTro == "QuanTriVien";
        isWarehouse = currentUser.TenVaiTro == "NhanVienKho";
    
    Text = "Quản lý hàng lỗi";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1250, 780);
        MinimumSize = new Size(1000, 650);
        BackColor = Color.FromArgb(245, 247, 250);
        Font = new Font("Segoe UI", 9F);

        BuildInterface();
        LoadReceipts();
        LoadReports();
        LoadReturns();
    }

    private SqlConnection GetConnection()
    {
        return Database.GetConnection();
    }

    private void BuildInterface()
    {
        var header = new Panel
        {
            Dock = DockStyle.Top,
            Height = 65,
            BackColor = Color.FromArgb(22, 101, 52)
        };

        var title = new Label
        {
            Text = "QUẢN LÝ HÀNG LỖI",
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 16, FontStyle.Bold),
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(20, 0, 0, 0)
        };

        header.Controls.Add(title);

        tabs.Dock = DockStyle.Fill;
        tabs.Font = new Font("Segoe UI", 10);

        if (isAdmin || isWarehouse)
        {
            tabs.TabPages.Add(CreateTabPage("Lập biên bản", BuildCreateTabContent()));
        }

        tabs.TabPages.Add(CreateTabPage("Biên bản hàng lỗi", BuildReportTabContent()));

        tabs.TabPages.Add(CreateTabPage("Trả nhà cung cấp", BuildReturnTabContent()));

        Controls.Add(tabs);
        Controls.Add(header);
    }

    private TabPage CreateTabPage(string title, Control content)
    {
        var page = new TabPage(title)
        {
            BackColor = Color.FromArgb(245, 247, 250)
        };

        page.Controls.Add(content);
        return page;
    }

    private Panel BuildCreateTabContent()
    {
        var panel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12) };

        var top = new Panel { Dock = DockStyle.Top, Height = 55 };

        var lblReceipt = new Label
        {
            Text = "Phiếu nhập:",
            AutoSize = true,
            Location = new Point(5, 17)
        };

        cboReceipt.Location = new Point(100, 12);
        cboReceipt.Width = 650;
        cboReceipt.DropDownStyle = ComboBoxStyle.DropDownList;

        ConfigureButton(btnLoadReceipt, "Tải chi tiết", 765, 10, 110);
        btnLoadReceipt.Click += (_, _) => LoadReceiptDetails();

        ConfigureButton(btnCreateReport, "Lập biên bản", 885, 10, 130);
        btnCreateReport.Click += (_, _) => CreateReport();

        top.Controls.AddRange(new Control[]
        {
            lblReceipt, cboReceipt, btnLoadReceipt, btnCreateReport
        });

        ConfigureGrid(dgvReceiptDetails);
        dgvReceiptDetails.Dock = DockStyle.Fill;
        dgvReceiptDetails.AllowUserToAddRows = false;
        dgvReceiptDetails.ReadOnly = false;
        dgvReceiptDetails.AutoGenerateColumns = true;

        panel.Controls.Add(dgvReceiptDetails);
        panel.Controls.Add(top);

        return panel;
    }



    private Panel BuildReportTabContent()
    {
        var panel = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(10)
        };

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 300,
            Panel1MinSize = 150,
            Panel2MinSize = 150
        };

        // Thanh chức năng gồm 2 hàng
        var top = new Panel
        {
            Dock = DockStyle.Top,
            Height = 112,
            BackColor = Color.White
        };

        // =========================
        // HÀNG 1: QUẢN LÝ BIÊN BẢN
        // =========================

        var lblManagement = new Label
        {
            Text = "QUẢN LÝ BIÊN BẢN",
            Location = new Point(5, 2),
            AutoSize = true,
            ForeColor = Color.FromArgb(22, 101, 52),
            Font = new Font("Segoe UI", 8, FontStyle.Bold)
        };

        ConfigureButton(btnRefreshReports, "Làm mới", 5, 20, 90);
        btnRefreshReports.Click += (_, _) => LoadReports();

        ConfigureButton(btnSupplierConfirmation, "Ghi nhận NCC", 105, 20, 125);
        btnSupplierConfirmation.Click += (_, _) => UpdateSupplierAcknowledgement();

        ConfigureButton(btnApprove, "Phê duyệt", 240, 20, 100);
        btnApprove.Click += (_, _) => ApproveReport();

        ConfigureButton(btnCancel, "Hủy biên bản", 350, 20, 110);
        btnCancel.Click += (_, _) => CancelReport();

        ConfigureButton(btnPrintReport, "In biên bản", 470, 20, 110);
        btnPrintReport.Click += (_, _) =>
        {
            try
            {
                ShowReportPrintPreview(GetSelectedReportId());
            }
            catch (Exception ex)
            {
                ShowError("Không thể in biên bản.", ex);
            }
        };

        // =========================
        // HÀNG 2: XỬ LÝ HÀNG LỖI
        // =========================

        var lblProcessing = new Label
        {
            Text = "XỬ LÝ HÀNG LỖI VÀ TRẢ NHÀ CUNG CẤP",
            Location = new Point(5, 59),
            AutoSize = true,
            ForeColor = Color.FromArgb(22, 101, 52),
            Font = new Font("Segoe UI", 8, FontStyle.Bold)
        };

        ConfigureButton(btnKeep, "Giữ lại", 5, 77, 85);
        btnKeep.Click += (_, _) => UpdateResolution("GiuLai");

        ConfigureButton(btnDiscard, "Hủy bỏ hàng lỗi", 100, 77, 130);
        btnDiscard.Click += (_, _) => UpdateResolution("HuyBo");

        ConfigureButton(btnCreateReturn, "Lập phiếu trả NCC", 245, 77, 145);
        btnCreateReturn.Click += (_, _) => CreateSupplierReturn();

        // Phân quyền
        btnApprove.Visible = isAdmin;
        btnCancel.Visible = isAdmin;
        btnKeep.Visible = isAdmin;
        btnDiscard.Visible = isAdmin;

        btnCreateReturn.Visible = isAdmin || isWarehouse;
        btnSupplierConfirmation.Visible = isAdmin || isWarehouse;
        btnPrintReport.Visible = isAdmin || isWarehouse;

        // Màu nút hủy: phân biệt thao tác có tính chất hủy bỏ
        btnCancel.BackColor = Color.FromArgb(198, 40, 40);
        btnDiscard.BackColor = Color.FromArgb(198, 40, 40);

        top.Controls.AddRange(new Control[]
        {
        lblManagement,
        btnRefreshReports,
        btnSupplierConfirmation,
        btnApprove,
        btnCancel,
        btnPrintReport,

        lblProcessing,
        btnKeep,
        btnDiscard,
        btnCreateReturn
        });

        // =========================
        // BẢNG DANH SÁCH BIÊN BẢN
        // =========================

        ConfigureGrid(dgvReports);
        dgvReports.Dock = DockStyle.Fill;
        dgvReports.SelectionChanged += (_, _) => LoadReportDetails();

        // =========================
        // BẢNG CHI TIẾT HÀNG LỖI
        // =========================

        ConfigureGrid(dgvDetails);
        dgvDetails.Dock = DockStyle.Fill;
        dgvDetails.MultiSelect = true;
        dgvDetails.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

        split.Panel1.Controls.Add(dgvReports);
        split.Panel2.Controls.Add(dgvDetails);

        panel.Controls.Add(split);
        panel.Controls.Add(top);

        return panel;
    }



    private Panel BuildReturnTabContent()
    {
        var panel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10) };

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterDistance = 300,
            Panel1MinSize = 150,
            Panel2MinSize = 150
        };

        var top = new Panel { Dock = DockStyle.Top, Height = 48 };

        ConfigureButton(btnRefreshReturns, "Làm mới", 5, 7, 100);
        btnRefreshReturns.Click += (_, _) => LoadReturns();

        ConfigureButton(btnConfirmReturn, "Xác nhận trả NCC", 115, 7, 150);
        btnConfirmReturn.Click += (_, _) => ConfirmSupplierReturn();

        ConfigureButton(btnPrintReturn, "In phiếu trả", 275, 7, 120);
        btnPrintReturn.Click += (_, _) =>
        {
            try
            {
                ShowReturnPrintPreview();
            }
            catch (Exception ex)
            {
                ShowError("Không thể in phiếu trả nhà cung cấp.", ex);
            }
        };
        btnConfirmReturn.Visible = isAdmin;
        btnPrintReturn.Visible = isAdmin || isWarehouse;

        top.Controls.AddRange(new Control[]
        {
        btnRefreshReturns,
        btnConfirmReturn,
        btnPrintReturn
        });

        ConfigureGrid(dgvReturns);
        dgvReturns.Dock = DockStyle.Fill;
        dgvReturns.SelectionChanged += (_, _) => LoadReturnDetails();

        ConfigureGrid(dgvReturnDetails);
        dgvReturnDetails.Dock = DockStyle.Fill;

        split.Panel1.Controls.Add(dgvReturns);
        split.Panel2.Controls.Add(dgvReturnDetails);

        panel.Controls.Add(split);
        panel.Controls.Add(top);

        return panel;
    }


    private void ConfigureGrid(DataGridView grid)
    {
        grid.BackgroundColor = Color.White;
        grid.BorderStyle = BorderStyle.FixedSingle;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.ReadOnly = true;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.RowHeadersVisible = false;
        grid.AutoGenerateColumns = true;

        grid.EnableHeadersVisualStyles = false;
        grid.ColumnHeadersDefaultCellStyle.BackColor =
            Color.FromArgb(22, 101, 52);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        grid.ColumnHeadersDefaultCellStyle.Font =
            new Font("Segoe UI", 9, FontStyle.Bold);
        grid.ColumnHeadersHeight = 45;
        grid.RowTemplate.Height = 32;
    }

    private void ConfigureButton(
        Button button, string text, int x, int y, int width)
    {
        button.Text = text;
        button.Location = new Point(x, y);
        button.Size = new Size(width, 34);
        button.FlatStyle = FlatStyle.Flat;
        button.FlatAppearance.BorderSize = 0;
        button.BackColor = Color.FromArgb(22, 101, 52);
        button.ForeColor = Color.White;
        button.Font = new Font("Segoe UI", 9, FontStyle.Bold);
        button.Cursor = Cursors.Hand;
    }

    private void LoadReceipts()
    {
        try
        {
            using var conn = GetConnection();
            using var cmd = new SqlCommand(@"
                SELECT
                    pn.ma_phieu_nhap,
                    CONCAT(
                        N'Phiếu nhập #', pn.ma_phieu_nhap,
                        N' - ', ncc.ten_ncc,
                        N' - ', CONVERT(nvarchar(10), pn.ngay_nhap, 103)
                    ) AS ten_hien_thi
                FROM PHIEU_NHAP pn
                INNER JOIN NHA_CUNG_CAP ncc
                    ON ncc.ma_ncc = pn.ma_ncc
                WHERE pn.trang_thai = 'DaNhap'
                ORDER BY pn.ngay_nhap DESC, pn.ma_phieu_nhap DESC;", conn);

            conn.Open();

            var table = new DataTable();
            using var adapter = new SqlDataAdapter(cmd);
            adapter.Fill(table);

            cboReceipt.DataSource = table;
            cboReceipt.DisplayMember = "ten_hien_thi";
            cboReceipt.ValueMember = "ma_phieu_nhap";
        }
        catch (Exception ex)
        {
            ShowError("Không tải được danh sách phiếu nhập.", ex);
        }
    }

    private void LoadReceiptDetails()
    {
        if (cboReceipt.SelectedValue == null)
            return;

        try
        {
            int receiptId = Convert.ToInt32(cboReceipt.SelectedValue);

            using var conn = GetConnection();
            using var cmd = new SqlCommand(@"
                SELECT
                    CAST(0 AS bit) AS chon,
                    ct.ma_chi_tiet_phieu_nhap,
                    ct.ma_san_pham,
                    sp.sku,
                    sp.ten_san_pham,
                    lh.ma_lo_hang,
                    lh.ma_lo_ncc,
                    lh.so_luong_con_lai,
                    CAST(0 AS decimal(18,3)) AS so_luong_hang_loi,
                    CAST(N'' AS nvarchar(255)) AS ghi_chu
                FROM CHI_TIET_PHIEU_NHAP ct
                INNER JOIN SAN_PHAM sp
                    ON sp.ma_san_pham = ct.ma_san_pham
                INNER JOIN LO_HANG lh
                    ON lh.ma_chi_tiet_phieu_nhap =
                       ct.ma_chi_tiet_phieu_nhap
                WHERE ct.ma_phieu_nhap = @receipt
                  AND lh.so_luong_con_lai > 0
                ORDER BY sp.ten_san_pham, lh.ma_lo_hang;", conn);

            cmd.Parameters.Add("@receipt", SqlDbType.Int).Value = receiptId;

            var table = new DataTable();
            using var adapter = new SqlDataAdapter(cmd);
            adapter.Fill(table);

            dgvReceiptDetails.DataSource = table;

            // Khóa toàn bộ cột trước
            foreach (DataGridViewColumn column in dgvReceiptDetails.Columns)
            {
                column.ReadOnly = true;
            }

            // Chỉ cho phép chỉnh sửa 3 cột cần thiết
            foreach (string column in new[]
            {
    "chon", "so_luong_hang_loi", "ghi_chu"
})
            {
                if (dgvReceiptDetails.Columns.Contains(column))
                    dgvReceiptDetails.Columns[column]!.ReadOnly = false;
            }

            if (dgvReceiptDetails.Columns.Contains("chon"))
            {
                dgvReceiptDetails.Columns["chon"]!.HeaderText = "Chọn";
                dgvReceiptDetails.Columns["chon"]!.Width = 55;
            }

            SetColumnHeader(dgvReceiptDetails, "ma_chi_tiet_phieu_nhap", "Mã chi tiết nhập");
            SetColumnHeader(dgvReceiptDetails, "ma_san_pham", "Mã sản phẩm");
            SetColumnHeader(dgvReceiptDetails, "sku", "SKU");
            SetColumnHeader(dgvReceiptDetails, "ten_san_pham", "Tên sản phẩm");
            SetColumnHeader(dgvReceiptDetails, "ma_lo_hang", "Mã lô");
            SetColumnHeader(dgvReceiptDetails, "ma_lo_ncc", "Mã lô NCC");
            SetColumnHeader(dgvReceiptDetails, "so_luong_con_lai", "Tồn hiện tại");
            SetColumnHeader(dgvReceiptDetails, "so_luong_hang_loi", "Số lượng lỗi");
            SetColumnHeader(dgvReceiptDetails, "ghi_chu", "Ghi chú");

           
            if (dgvReceiptDetails.Columns.Contains("so_luong_hang_loi"))
                dgvReceiptDetails.Columns["so_luong_hang_loi"]!.DefaultCellStyle.Format = "N3";
        }
        catch (Exception ex)
        {
            ShowError("Không tải được chi tiết phiếu nhập.", ex);
        }
    }

    private void CreateReport()
    {
        try
        {
            if (cboReceipt.SelectedValue == null)
            {
                MessageBox.Show("Vui lòng chọn phiếu nhập.");
                return;
            }

            dgvReceiptDetails.EndEdit();

            int receiptId = Convert.ToInt32(cboReceipt.SelectedValue);

            var tvp = new DataTable();
            tvp.Columns.Add("ma_chi_tiet_phieu_nhap", typeof(int));
            tvp.Columns.Add("ma_san_pham", typeof(int));
            tvp.Columns.Add("so_luong_hang_loi", typeof(decimal));
            tvp.Columns.Add("ma_lo_hang", typeof(int));
            tvp.Columns.Add("ghi_chu", typeof(string));

            foreach (DataGridViewRow row in dgvReceiptDetails.Rows)
            {
                if (row.IsNewRow)
                    continue;

                bool selected = Convert.ToBoolean(row.Cells["chon"].Value ?? false);
                if (!selected)
                    continue;

                if (!decimal.TryParse(
                     Convert.ToString(row.Cells["so_luong_hang_loi"].Value),
                      out decimal quantity))
                {
                    throw new Exception(
                        "Số lượng hàng lỗi phải là số hợp lệ.");
                }

                
                if (decimal.Round(quantity, 3) != quantity)
                {
                    throw new Exception(
                        "Số lượng hàng lỗi chỉ được nhập tối đa 3 chữ số thập phân.");
                }

                if (quantity <= 0)
                    throw new Exception("Số lượng hàng lỗi phải lớn hơn 0.");

                decimal available = Convert.ToDecimal(
                    row.Cells["so_luong_con_lai"].Value);

                if (quantity > available)
                    throw new Exception("Số lượng lỗi không được lớn hơn tồn hiện tại của lô.");

                tvp.Rows.Add(
                    Convert.ToInt32(row.Cells["ma_chi_tiet_phieu_nhap"].Value),
                    Convert.ToInt32(row.Cells["ma_san_pham"].Value),
                    quantity,
                    Convert.ToInt32(row.Cells["ma_lo_hang"].Value),
                    Convert.ToString(row.Cells["ghi_chu"].Value) ?? ""
                );
            }

            if (tvp.Rows.Count == 0)
                throw new Exception("Bạn chưa chọn lô hàng lỗi nào.");

            using var conn = GetConnection();
            using var cmd = new SqlCommand("sp_GhiNhanBienBanHangLoi", conn);
            cmd.CommandType = CommandType.StoredProcedure;

            cmd.Parameters.Add("@ma_phieu_nhap", SqlDbType.Int).Value = receiptId;
            cmd.Parameters.Add("@ma_nhan_vien", SqlDbType.Int).Value =
                currentUser.MaNhanVien;
            cmd.Parameters.Add("@ghi_chu", SqlDbType.NVarChar, 255).Value =
                DBNull.Value;

            var detailParameter = cmd.Parameters.Add(
                "@ChiTiet", SqlDbType.Structured);
            detailParameter.TypeName = "dbo.TVP_ChiTietHangLoi";
            detailParameter.Value = tvp;
            conn.Open();

            int maBienBanMoi;

            using (var reader = cmd.ExecuteReader())
            {
                if (!reader.Read())
                    throw new Exception("Không lấy được mã biên bản vừa tạo.");

                maBienBanMoi = Convert.ToInt32(
                    reader["ma_bien_ban_hang_loi"]
                );
            }

            MessageBox.Show(
            $"Lập biên bản hàng lỗi thành công.\nMã biên bản: {maBienBanMoi}",
            "Thông báo",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information
               );

            LoadReceiptDetails();
            LoadReports();

            ShowReportPrintPreview(maBienBanMoi);

        }
        catch (Exception ex)
        {
            ShowError("Không thể lập biên bản hàng lỗi.", ex);
        }
    }
    private void ShowReportPrintPreview(int reportId)
    {
        try
        {
            using var conn = GetConnection();
            conn.Open();

            // Lấy thông tin biên bản và xác nhận nhà cung cấp
            using (var cmd = new SqlCommand(@"
            SELECT
                bb.ma_bien_ban_hang_loi,
                bb.ma_phieu_nhap,
                bb.ngay_lap,
                ISNULL(ncc.ten_ncc, N'') AS ten_ncc,
                ISNULL(nv.ho_ten, N'') AS nguoi_lap,
                ISNULL(bb.ghi_chu, N'') AS ghi_chu,

                bb.trang_thai,
                bb.trang_thai_xac_nhan_ncc,
                ISNULL(bb.nguoi_dai_dien_ncc, N'') AS nguoi_dai_dien_ncc,
                ISNULL(bb.y_kien_ncc, N'') AS y_kien_ncc,
                bb.ngay_xac_nhan_ncc,
                ISNULL(nvg.ho_ten, N'') AS nhan_vien_ghi_nhan_ncc,
                ISNULL(nvduyet.ho_ten, N'') AS nguoi_duyet

            FROM BIEN_BAN_HANG_LOI bb
            INNER JOIN PHIEU_NHAP pn
                ON pn.ma_phieu_nhap = bb.ma_phieu_nhap
            INNER JOIN NHA_CUNG_CAP ncc
                ON ncc.ma_ncc = pn.ma_ncc
            INNER JOIN NHAN_VIEN nv
                ON nv.ma_nhan_vien = bb.ma_nhan_vien
            LEFT JOIN NHAN_VIEN nvg
                ON nvg.ma_nhan_vien = bb.ma_nhan_vien_ghi_nhan_ncc
            LEFT JOIN NHAN_VIEN nvduyet
                ON nvduyet.ma_nhan_vien = bb.ma_nguoi_duyet
            WHERE bb.ma_bien_ban_hang_loi = @id;", conn))
            {
                cmd.Parameters.Add("@id", SqlDbType.Int).Value = reportId;

                using var reader = cmd.ExecuteReader();

                if (!reader.Read())
                    throw new Exception("Không tìm thấy thông tin biên bản.");

                printReportCode = Convert.ToString(
                    reader["ma_bien_ban_hang_loi"]) ?? "";

                printReceiptCode = Convert.ToString(
                    reader["ma_phieu_nhap"]) ?? "";

                printSupplier = Convert.ToString(
                    reader["ten_ncc"]) ?? "";

                printCreator = Convert.ToString(
                    reader["nguoi_lap"]) ?? "";

                printDate = Convert.ToDateTime(reader["ngay_lap"])
                    .ToString("dd/MM/yyyy HH:mm");

                printNote = Convert.ToString(reader["ghi_chu"]) ?? "";

                string rawStatus = Convert.ToString(
                    reader["trang_thai_xac_nhan_ncc"]) ?? "ChuaXacNhan";

                printSupplierStatus = rawStatus switch
                {
                    "DaXacNhan" => "Nhà cung cấp xác nhận",
                    "KhongDongY" => "Nhà cung cấp không đồng ý",
                    "KhongCoMat" => "Đại diện nhà cung cấp vắng mặt",
                    _ => "Chưa ghi nhận xác nhận của nhà cung cấp"
                };

                printSupplierRepresentative = Convert.ToString(
                    reader["nguoi_dai_dien_ncc"]) ?? "";

                printSupplierOpinion = Convert.ToString(
                    reader["y_kien_ncc"]) ?? "";

                printSupplierDate = reader["ngay_xac_nhan_ncc"] == DBNull.Value
                    ? ""
                    : Convert.ToDateTime(reader["ngay_xac_nhan_ncc"])
                        .ToString("dd/MM/yyyy HH:mm");

                printSupplierRecorder = Convert.ToString(
                    reader["nhan_vien_ghi_nhan_ncc"]) ?? "";

                string reportStatus = Convert.ToString(
                    reader["trang_thai"]) ?? "";

                printApprover = reportStatus == "DaDuyet"
                    ? Convert.ToString(reader["nguoi_duyet"]) ?? ""
                    : "";
            }

            // Lấy chi tiết hàng lỗi
            using (var cmd = new SqlCommand(@"
            SELECT
                sp.sku,
                sp.ten_san_pham,
                ct.ma_lo_hang,
                ct.so_luong_hang_loi,
                ISNULL(ct.ghi_chu, N'') AS ghi_chu
            FROM CHI_TIET_HANG_LOI ct
            INNER JOIN SAN_PHAM sp
                ON sp.ma_san_pham = ct.ma_san_pham
            WHERE ct.ma_bien_ban_hang_loi = @id
            ORDER BY ct.ma_chi_tiet_hang_loi;", conn))
            {
                cmd.Parameters.Add("@id", SqlDbType.Int).Value = reportId;

                printReportDetails = new DataTable();

                using var adapter = new SqlDataAdapter(cmd);
                adapter.Fill(printReportDetails);
            }

            if (printReportDetails.Rows.Count == 0)
                throw new Exception("Biên bản không có chi tiết hàng lỗi.");

            printRowIndex = 0;
            printPageNumber = 0;

            reportPrintDocument.PrintPage -= PrintReportPage;
            reportPrintDocument.PrintPage += PrintReportPage;

            reportPrintDocument.DocumentName =
                $"BienBanHangLoi_{reportId}";

            reportPrintDocument.DefaultPageSettings.PaperSize =
                new PaperSize("A4", 827, 1169);

            reportPrintDocument.DefaultPageSettings.Landscape = false;
            reportPrintDocument.DefaultPageSettings.Margins =
                new Margins(50, 50, 50, 50);

            using var preview = new PrintPreviewDialog
            {
                Document = reportPrintDocument,
                Width = 1100,
                Height = 800,
                StartPosition = FormStartPosition.CenterParent
            };

            preview.ShowDialog(this);
        }
        catch (Exception ex)
        {
            ShowError("Không thể tạo bản xem trước biên bản.", ex);
        }
    }
    private void PrintReportPage(object? sender, PrintPageEventArgs e)
    {
        if (printReportDetails == null)
            return;

        Graphics g = e.Graphics;

        using var titleFont = new Font("Arial", 15, FontStyle.Bold);
        using var headingFont = new Font("Arial", 10, FontStyle.Bold);
        using var normalFont = new Font("Arial", 9);
        using var smallFont = new Font("Arial", 8);

        using var center = new StringFormat
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center,
            Trimming = StringTrimming.Word
        };

        using var left = new StringFormat
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Center,
            Trimming = StringTrimming.Word
        };

        int x = e.MarginBounds.Left;
        int width = e.MarginBounds.Width;
        int y = e.MarginBounds.Top;
        int bottom = e.MarginBounds.Bottom;

        printPageNumber++;

        // Phần đầu trang
        g.DrawString(
            "HƯNG LONG MINI MART",
            headingFont,
            Brushes.Black,
            new RectangleF(x, y, width, 22),
            center);

        y += 28;

        g.DrawString(
            "BIÊN BẢN GHI NHẬN HÀNG LỖI",
            titleFont,
            Brushes.Black,
            new RectangleF(x, y, width, 30),
            center);

        y += 40;

        g.DrawString($"Mã biên bản: {printReportCode}", normalFont, Brushes.Black, x, y);
        y += 20;

        g.DrawString($"Phiếu nhập: {printReceiptCode}", normalFont, Brushes.Black, x, y);
        y += 20;

        g.DrawString($"Nhà cung cấp: {printSupplier}", normalFont, Brushes.Black, x, y);
        y += 20;

        g.DrawString($"Người lập: {printCreator}", normalFont, Brushes.Black, x, y);
        y += 20;

        g.DrawString($"Ngày lập: {printDate}", normalFont, Brushes.Black, x, y);
        y += 20;

        if (!string.IsNullOrWhiteSpace(printNote))
        {
            SizeF noteSize = g.MeasureString(
                "Ghi chú: " + printNote,
                normalFont,
                width);

            float noteHeight = Math.Max(22, noteSize.Height + 4);

            g.DrawString(
                "Ghi chú: " + printNote,
                normalFont,
                Brushes.Black,
                new RectangleF(x, y, width, noteHeight),
                left);

            y += (int)noteHeight + 5;
        }

        y += 8;

        // Bảng chi tiết
        int[] columnWidths =
        {
        75,
        190,
        65,
        85,
        width - 415
    };

        string[] headers =
        {
        "SKU",
        "Tên sản phẩm",
        "Mã lô",
        "SL hàng lỗi",
        "Ghi chú"
    };

        int headerHeight = 30;
        int rowHeight = 42;

        int currentX = x;

        for (int i = 0; i < headers.Length; i++)
        {
            DrawPrintCell(
                g,
                headers[i],
                headingFont,
                currentX,
                y,
                columnWidths[i],
                headerHeight,
                center);

            currentX += columnWidths[i];
        }

        y += headerHeight;

        // Dành chỗ cho phần xác nhận và chữ ký ở trang cuối
        const int finalSectionReserve = 250;

        while (printRowIndex < printReportDetails.Rows.Count)
        {
            if (y + rowHeight > bottom - finalSectionReserve)
            {
                e.HasMorePages = true;
                return;
            }

            DataRow row = printReportDetails.Rows[printRowIndex];

            string[] values =
            {
            Convert.ToString(row["sku"]) ?? "",
            Convert.ToString(row["ten_san_pham"]) ?? "",
            Convert.ToString(row["ma_lo_hang"]) ?? "",
            Convert.ToDecimal(row["so_luong_hang_loi"]).ToString("N3"),
            Convert.ToString(row["ghi_chu"]) ?? ""
        };

            currentX = x;

            for (int i = 0; i < values.Length; i++)
            {
                DrawPrintCell(
                    g,
                    values[i],
                    smallFont,
                    currentX,
                    y,
                    columnWidths[i],
                    rowHeight,
                    i == 3 ? center : left);

                currentX += columnWidths[i];
            }

            y += rowHeight;
            printRowIndex++;
        }

        // Chỉ in phần xác nhận ở trang cuối
        y += 15;

        g.DrawLine(Pens.Black, x, y, x + width, y);
        y += 8;

        g.DrawString(
            "THÔNG TIN XÁC NHẬN NHÀ CUNG CẤP",
            headingFont,
            Brushes.Black,
            x,
            y);

        y += 23;

        g.DrawString(
            $"Tình trạng: {printSupplierStatus}",
            normalFont,
            Brushes.Black,
            x,
            y);

        y += 20;

        if (!string.IsNullOrWhiteSpace(printSupplierRepresentative))
        {
            g.DrawString(
                $"Người đại diện NCC: {printSupplierRepresentative}",
                normalFont,
                Brushes.Black,
                x,
                y);

            y += 20;
        }

        if (!string.IsNullOrWhiteSpace(printSupplierDate))
        {
            g.DrawString(
                $"Thời điểm ghi nhận: {printSupplierDate}",
                normalFont,
                Brushes.Black,
                x,
                y);

            y += 20;
        }

        if (!string.IsNullOrWhiteSpace(printSupplierRecorder))
        {
            g.DrawString(
                $"Nhân viên ghi nhận: {printSupplierRecorder}",
                normalFont,
                Brushes.Black,
                x,
                y);

            y += 20;
        }

        if (!string.IsNullOrWhiteSpace(printSupplierOpinion))
        {
            string opinionText = "Ý kiến / nội dung ghi nhận: " +
                                 printSupplierOpinion;

            SizeF opinionSize = g.MeasureString(
                opinionText,
                smallFont,
                width);

            float opinionHeight = Math.Max(30, opinionSize.Height + 5);

            g.DrawString(
                opinionText,
                smallFont,
                Brushes.Black,
                new RectangleF(x, y, width, opinionHeight),
                left);

            y += (int)opinionHeight + 5;
        }

        y += 12;

        // Ba khu vực ký tên riêng biệt
        int signatureWidth = width / 3;

        g.DrawString(
            "Người lập biên bản",
            headingFont,
            Brushes.Black,
            new RectangleF(x, y, signatureWidth, 22),
            center);

        string supplierSignatureTitle =
            printSupplierStatus == "Đại diện nhà cung cấp vắng mặt"
                ? "Đại diện NCC vắng mặt"
                : "Đại diện nhà cung cấp";

        g.DrawString(
            supplierSignatureTitle,
            headingFont,
            Brushes.Black,
            new RectangleF(x + signatureWidth, y, signatureWidth, 22),
            center);

        g.DrawString(
            "Người phê duyệt",
            headingFont,
            Brushes.Black,
            new RectangleF(x + signatureWidth * 2, y, width - signatureWidth * 2, 22),
            center);

        y += 22;

        g.DrawString(
            "(Ký và ghi rõ họ tên)",
            smallFont,
            Brushes.Black,
            new RectangleF(x, y, signatureWidth, 20),
            center);

        if (printSupplierStatus != "Đại diện nhà cung cấp vắng mặt")
        {
            g.DrawString(
                "(Ký và ghi rõ họ tên nếu có)",
                smallFont,
                Brushes.Black,
                new RectangleF(x + signatureWidth, y, signatureWidth, 20),
                center);
        }

        g.DrawString(
            "(Ký và ghi rõ họ tên)",
            smallFont,
            Brushes.Black,
            new RectangleF(x + signatureWidth * 2, y, width - signatureWidth * 2, 20),
            center);

        // In tên người lập và người phê duyệt (nếu đã được duyệt).
        // Để trống khu vực chữ ký của đại diện NCC để ký trực tiếp.

        y += 65;

        g.DrawString(
            printCreator,
            normalFont,
            Brushes.Black,
            new RectangleF(x, y, signatureWidth, 22),
            center);


        if (!string.IsNullOrWhiteSpace(printApprover))
        {
            g.DrawString(
                printApprover,
                normalFont,
                Brushes.Black,
                new RectangleF(
                    x + signatureWidth * 2,
                    y,
                    width - signatureWidth * 2,
                    22),
                center);
        }

        e.HasMorePages = false;
    }
    private void DrawPrintCell(
    Graphics g,
    string text,
    Font font,
    int x,
    int y,
    int width,
    int height,
    StringFormat format)
    {
        var rectangle = new Rectangle(x, y, width, height);

        g.DrawRectangle(Pens.Black, rectangle);

        var textRectangle = new RectangleF(
            x + 3,
            y + 2,
            width - 6,
            height - 4);

        g.DrawString(
            text,
            font,
            Brushes.Black,
            textRectangle,
            format);
    }
    private void LoadReports()
    {
        try
        {
            using var conn = GetConnection();
            using var cmd = new SqlCommand(@"
            SELECT
                bb.ma_bien_ban_hang_loi,
                bb.ma_phieu_nhap,
                bb.ngay_lap,
                nv.ho_ten AS nguoi_lap,
                nd.ho_ten AS nguoi_duyet,

                CASE bb.trang_thai
                    WHEN 'ChoDuyet' THEN N'Chờ duyệt'
                    WHEN 'DaDuyet' THEN N'Đã duyệt'
                    WHEN 'DaHuy' THEN N'Đã hủy'
                    ELSE bb.trang_thai
                END AS trang_thai,

                CASE bb.trang_thai_xac_nhan_ncc
                    WHEN 'ChuaXacNhan' THEN N'Chưa ghi nhận'
                    WHEN 'DaXacNhan' THEN N'NCC xác nhận'
                    WHEN 'KhongDongY' THEN N'NCC không đồng ý'
                    WHEN 'KhongCoMat' THEN N'NCC vắng mặt'
                    ELSE bb.trang_thai_xac_nhan_ncc
                END AS xac_nhan_ncc,

                bb.nguoi_dai_dien_ncc,
                bb.y_kien_ncc,
                bb.ngay_xac_nhan_ncc,
                nvg.ho_ten AS nhan_vien_ghi_nhan_ncc,

                bb.ghi_chu

            FROM BIEN_BAN_HANG_LOI bb

            INNER JOIN NHAN_VIEN nv
                ON nv.ma_nhan_vien = bb.ma_nhan_vien

            LEFT JOIN NHAN_VIEN nd
                ON nd.ma_nhan_vien = bb.ma_nguoi_duyet

            LEFT JOIN NHAN_VIEN nvg
                ON nvg.ma_nhan_vien = bb.ma_nhan_vien_ghi_nhan_ncc

            ORDER BY bb.ngay_lap DESC,
                     bb.ma_bien_ban_hang_loi DESC;", conn);

            var table = new DataTable();
            using var adapter = new SqlDataAdapter(cmd);
            adapter.Fill(table);

            dgvReports.DataSource = table;

            SetColumnHeader(dgvReports, "ma_bien_ban_hang_loi", "Mã biên bản");
            SetColumnHeader(dgvReports, "ma_phieu_nhap", "Mã phiếu nhập");
            SetColumnHeader(dgvReports, "ngay_lap", "Ngày lập");
            SetColumnHeader(dgvReports, "nguoi_lap", "Người lập");
            SetColumnHeader(dgvReports, "nguoi_duyet", "Người duyệt");
            SetColumnHeader(dgvReports, "trang_thai", "Trạng thái");
            SetColumnHeader(dgvReports, "xac_nhan_ncc", "Xác nhận NCC");
            SetColumnHeader(dgvReports, "nguoi_dai_dien_ncc", "Đại diện NCC");
            SetColumnHeader(dgvReports, "y_kien_ncc", "Ý kiến NCC");
            SetColumnHeader(dgvReports, "ngay_xac_nhan_ncc", "Ngày ghi nhận");
            SetColumnHeader(dgvReports, "nhan_vien_ghi_nhan_ncc", "Nhân viên ghi nhận");
            SetColumnHeader(dgvReports, "ghi_chu", "Ghi chú");

            LoadReportDetails();
        }
        catch (Exception ex)
        {
            ShowError("Không tải được danh sách biên bản.", ex);
        }
    }

    private void LoadReportDetails()
    {
        if (dgvReports.CurrentRow == null)
        {
            dgvDetails.DataSource = null;
            return;
        }

        try
        {
            int reportId = Convert.ToInt32(
                dgvReports.CurrentRow.Cells["ma_bien_ban_hang_loi"].Value);

            using var conn = GetConnection();
            using var cmd = new SqlCommand(@"
                SELECT
                    ct.ma_chi_tiet_hang_loi,
                    ct.ma_bien_ban_hang_loi,
                    ct.ma_san_pham,
                    sp.sku,
                    sp.ten_san_pham,
                    ct.ma_lo_hang,
                    ct.so_luong_hang_loi,
                    ct.so_luong_tra,
                    ct.phuong_an_xu_ly AS ma_phuong_an_xu_ly,
                        CASE ct.phuong_an_xu_ly
                            WHEN 'ChoXuLy' THEN N'Chờ xử lý'
                            WHEN 'GiuLai' THEN N'Giữ lại'
                            WHEN 'HuyBo' THEN N'Hủy bỏ'
                            WHEN 'TraNCC' THEN N'Trả nhà cung cấp'
                            ELSE ct.phuong_an_xu_ly
                        END AS phuong_an_xu_ly,
                    ct.ma_phieu_tra_ncc,
                    ct.ghi_chu
                FROM CHI_TIET_HANG_LOI ct
                INNER JOIN SAN_PHAM sp
                    ON sp.ma_san_pham = ct.ma_san_pham
                WHERE ct.ma_bien_ban_hang_loi = @id
                ORDER BY ct.ma_chi_tiet_hang_loi;", conn);

            cmd.Parameters.Add("@id", SqlDbType.Int).Value = reportId;

            var table = new DataTable();
            using var adapter = new SqlDataAdapter(cmd);
            adapter.Fill(table);

            dgvDetails.DataSource = table;
            if (dgvDetails.Columns.Contains("ma_phuong_an_xu_ly"))
                dgvDetails.Columns["ma_phuong_an_xu_ly"]!.Visible = false;
            SetColumnHeader(dgvDetails, "ma_chi_tiet_hang_loi", "Mã chi tiết");
            SetColumnHeader(dgvDetails, "ma_san_pham", "Mã sản phẩm");
            SetColumnHeader(dgvDetails, "sku", "SKU");
            SetColumnHeader(dgvDetails, "ten_san_pham", "Tên sản phẩm");
            SetColumnHeader(dgvDetails, "ma_lo_hang", "Mã lô");
            SetColumnHeader(dgvDetails, "so_luong_hang_loi", "Số lượng lỗi");
            SetColumnHeader(dgvDetails, "so_luong_tra", "Số lượng trả");
            SetColumnHeader(dgvDetails, "phuong_an_xu_ly", "Phương án xử lý");
            SetColumnHeader(dgvDetails, "ma_phieu_tra_ncc", "Mã phiếu trả");
            SetColumnHeader(dgvDetails, "ghi_chu", "Ghi chú");
        }
        catch (Exception ex)
        {
            ShowError("Không tải được chi tiết biên bản.", ex);
        }
    }

    private int GetSelectedReportId()
    {
        if (dgvReports.CurrentRow == null)
            throw new Exception("Vui lòng chọn biên bản.");

        return Convert.ToInt32(
            dgvReports.CurrentRow.Cells["ma_bien_ban_hang_loi"].Value);
    }

    private int GetSelectedDetailId()
    {
        if (dgvDetails.CurrentRow == null)
            throw new Exception("Vui lòng chọn chi tiết hàng lỗi.");

        return Convert.ToInt32(
            dgvDetails.CurrentRow.Cells["ma_chi_tiet_hang_loi"].Value);
    }
    private void UpdateSupplierAcknowledgement()
    {
        try
        {
            int reportId = GetSelectedReportId();
            if (dgvReports.CurrentRow == null)
                throw new Exception("Vui lòng chọn biên bản.");

            string reportStatus = Convert.ToString(
                dgvReports.CurrentRow.Cells["trang_thai"].Value) ?? "";

            if (reportStatus != "Chờ duyệt")
            {
                MessageBox.Show(
                    "Chỉ được ghi nhận xác nhận nhà cung cấp đối với biên bản đang chờ duyệt.",
                    "Không thể thực hiện",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }
            
            using var dialog = new Form
            {
                Text = "Ghi nhận xác nhận nhà cung cấp",
                Size = new Size(540, 390),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false
            };

            var lblStatus = new Label
            {
                Text = "Tình trạng xác nhận:",
                Location = new Point(15, 20),
                AutoSize = true
            };

            var cboStatus = new ComboBox
            {
                Location = new Point(175, 16),
                Width = 320,
                DropDownStyle = ComboBoxStyle.DropDownList
            };

            cboStatus.Items.Add(new StatusItem("DaXacNhan", "Nhà cung cấp xác nhận"));
            cboStatus.Items.Add(new StatusItem("KhongDongY", "Nhà cung cấp không đồng ý"));
            cboStatus.Items.Add(new StatusItem("KhongCoMat", "Đại diện nhà cung cấp vắng mặt"));
            cboStatus.SelectedIndex = 0;

            var lblRepresentative = new Label
            {
                Text = "Người đại diện NCC:",
                Location = new Point(15, 65),
                AutoSize = true
            };

            var txtRepresentative = new TextBox
            {
                Location = new Point(175, 61),
                Width = 320,
                MaxLength = 100
            };

            var lblOpinion = new Label
            {
                Text = "Ý kiến / ghi nhận:",
                Location = new Point(15, 110),
                AutoSize = true
            };

            var txtOpinion = new TextBox
            {
                Location = new Point(175, 106),
                Width = 320,
                Height = 125,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                MaxLength = 1000
            };

            var lblNote = new Label
            {
                Text = "Lưu ý: Ghi đúng ý kiến thực tế của nhà cung cấp. Không tự ghi nhận thay chữ ký hoặc sự đồng ý.",
                Location = new Point(15, 245),
                Size = new Size(480, 45),
                ForeColor = Color.DarkRed
            };

            var btnSave = new Button
            {
                Text = "Lưu ghi nhận",
                Location = new Point(285, 300),
                Size = new Size(105, 35),
                DialogResult = DialogResult.None
            };

            var btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(400, 300),
                Size = new Size(95, 35),
                DialogResult = DialogResult.Cancel
            };

            btnSave.Click += (_, _) =>
            {
                if (cboStatus.SelectedItem is not StatusItem selected)
                    return;

                string representative = txtRepresentative.Text.Trim();
                string opinion = txtOpinion.Text.Trim();

                if ((selected.Value is "DaXacNhan" or "KhongDongY")
                    && string.IsNullOrWhiteSpace(representative))
                {
                    MessageBox.Show(
                        "Vui lòng nhập tên người đại diện nhà cung cấp.",
                        "Thiếu thông tin",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    txtRepresentative.Focus();
                    return;
                }

                if (string.IsNullOrWhiteSpace(opinion))
                {
                    MessageBox.Show(
                        "Vui lòng nhập ý kiến hoặc nội dung ghi nhận thực tế.",
                        "Thiếu thông tin",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    txtOpinion.Focus();
                    return;
                }

                try
                {
                    ExecuteProcedure(
                        "sp_CapNhatXacNhanNCC_BienBanHangLoi",
                        cmd =>
                        {
                            cmd.Parameters.Add(
                                "@ma_bien_ban_hang_loi",
                                SqlDbType.Int).Value = reportId;

                            cmd.Parameters.Add(
                                "@ma_nhan_vien_ghi_nhan",
                                SqlDbType.Int).Value = currentUser.MaNhanVien;

                            cmd.Parameters.Add(
                                "@trang_thai_xac_nhan",
                                SqlDbType.VarChar,
                                20).Value = selected.Value;

                            cmd.Parameters.Add(
                                "@nguoi_dai_dien",
                                SqlDbType.NVarChar,
                                100).Value =
                                string.IsNullOrWhiteSpace(representative)
                                    ? DBNull.Value
                                    : representative;

                            cmd.Parameters.Add(
                                "@y_kien",
                                SqlDbType.NVarChar,
                                1000).Value = opinion;
                        });

                    MessageBox.Show(
                        "Đã ghi nhận tình trạng xác nhận của nhà cung cấp.",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);

                    LoadReports();
                }
                catch (Exception ex)
                {
                    ShowError("Không thể ghi nhận xác nhận nhà cung cấp.", ex);
                }
            };

            dialog.Controls.AddRange(new Control[]
            {
            lblStatus,
            cboStatus,
            lblRepresentative,
            txtRepresentative,
            lblOpinion,
            txtOpinion,
            lblNote,
            btnSave,
            btnClose
            });

            dialog.CancelButton = btnClose;

            dialog.ShowDialog(this);
        }
        catch (Exception ex)
        {
            ShowError("Không thể mở chức năng ghi nhận nhà cung cấp.", ex);
        }
    }

    private sealed class StatusItem
    {
        public string Value { get; }
        public string Text { get; }

        public StatusItem(string value, string text)
        {
            Value = value;
            Text = text;
        }

        public override string ToString() => Text;
    }
    private void ApproveReport()
    {
        try
        {
            int reportId = GetSelectedReportId();
            if (dgvReports.CurrentRow == null)
                throw new Exception("Vui lòng chọn biên bản.");

            string supplierStatus = Convert.ToString(
                dgvReports.CurrentRow.Cells["xac_nhan_ncc"].Value) ?? "";

            if (supplierStatus == "Chưa ghi nhận")
            {
                MessageBox.Show(
                    "Chưa ghi nhận tình trạng xác nhận của nhà cung cấp.\n" +
                    "Vui lòng ghi nhận NCC xác nhận, không đồng ý hoặc vắng mặt trước khi phê duyệt.",
                    "Chưa đủ điều kiện phê duyệt",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }
            if (MessageBox.Show(
                "Bạn chắc chắn muốn phê duyệt biên bản này?",
                "Xác nhận",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            ExecuteProcedure(
                "sp_PheDuyetBienBanHangLoi",
                cmd =>
                {
                    cmd.Parameters.Add("@ma_bien_ban_hang_loi", SqlDbType.Int).Value = reportId;
                    cmd.Parameters.Add("@ma_nguoi_duyet", SqlDbType.Int).Value =
                        currentUser.MaNhanVien;
                });

            MessageBox.Show("Phê duyệt biên bản thành công.");
            LoadReports();
        }
        catch (Exception ex)
        {
            ShowError("Không thể phê duyệt biên bản.", ex);
        }
    }

    private void CancelReport()
    {
        try
        {
            int reportId = GetSelectedReportId();

            if (MessageBox.Show(
                "Hủy biên bản này? Tồn kho của các lô đã ghi nhận sẽ được hoàn lại theo Stored Procedure.",
                "Xác nhận hủy",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning) != DialogResult.Yes)
                return;

            ExecuteProcedure(
                "sp_HuyBienBanHangLoi",
                cmd =>
                {
                    cmd.Parameters.Add("@ma_bien_ban_hang_loi", SqlDbType.Int).Value = reportId;
                });

            MessageBox.Show("Hủy biên bản thành công.");
            LoadReports();
            LoadReceiptDetails();
        }
        catch (Exception ex)
        {
            ShowError("Không thể hủy biên bản.", ex);
        }
    }

    private void UpdateResolution(string resolution)
    {
        try
        {
            int detailId = GetSelectedDetailId();

            string display = resolution == "GiuLai" ? "Giữ lại" : "Hủy bỏ";

            if (MessageBox.Show(
                $"Xác nhận phương án xử lý: {display}?",
                "Xác nhận",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            ExecuteProcedure(
                "sp_CapNhatPhuongAnXuLyHangLoi",
                cmd =>
                {
                    cmd.Parameters.Add("@ma_chi_tiet_hang_loi", SqlDbType.Int).Value = detailId;
                    cmd.Parameters.Add("@ma_nhan_vien", SqlDbType.Int).Value =
                        currentUser.MaNhanVien;
                    cmd.Parameters.Add("@phuong_an_xu_ly", SqlDbType.VarChar, 20).Value =
                        resolution;
                });

            MessageBox.Show("Cập nhật phương án xử lý thành công.");
            LoadReportDetails();
        }
        catch (Exception ex)
        {
            ShowError("Không thể cập nhật phương án xử lý.", ex);
        }
    }

    private void CreateSupplierReturn()
    {
        try
        {
            int reportId = GetSelectedReportId();

            var selectedRows = dgvDetails.SelectedRows;

            if (selectedRows.Count == 0)
                throw new Exception("Vui lòng chọn ít nhất một chi tiết hàng lỗi.");

            var tvp = new DataTable();
            tvp.Columns.Add("ma_chi_tiet_hang_loi", typeof(int));

            foreach (DataGridViewRow row in selectedRows)
            {
                string resolution = Convert.ToString(
                    row.Cells["ma_phuong_an_xu_ly"].Value) ?? "";

                if (resolution != "ChoXuLy")
                    throw new Exception(
                        "Chỉ được chọn các chi tiết đang ở trạng thái Chờ xử lý.");

                tvp.Rows.Add(Convert.ToInt32(
                    row.Cells["ma_chi_tiet_hang_loi"].Value));
            }

            string? reason = PromptForReason();
            if (reason == null)
                return;

            using var conn = GetConnection();
            using var cmd = new SqlCommand("sp_LapPhieuTraNCC", conn);
            cmd.CommandType = CommandType.StoredProcedure;

            cmd.Parameters.Add("@ma_bien_ban_hang_loi", SqlDbType.Int).Value = reportId;
            cmd.Parameters.Add("@ma_nhan_vien", SqlDbType.Int).Value =
                currentUser.MaNhanVien;
            cmd.Parameters.Add("@ly_do_tra", SqlDbType.NVarChar, 255).Value = reason;

            var parameter = cmd.Parameters.Add("@ChiTiet", SqlDbType.Structured);
            parameter.TypeName = "dbo.TVP_ChiTietTraNCC";
            parameter.Value = tvp;

            conn.Open();
            cmd.ExecuteNonQuery();

            MessageBox.Show("Lập phiếu trả nhà cung cấp thành công.");
            LoadReportDetails();
            LoadReturns();
        }
        catch (Exception ex)
        {
            ShowError("Không thể lập phiếu trả nhà cung cấp.", ex);
        }
    }

    private string? PromptForReason()
    {
        using var dialog = new Form
        {
            Text = "Lý do trả nhà cung cấp",
            Size = new Size(450, 200),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false
        };

        var input = new TextBox
        {
            Multiline = true,
            Location = new Point(15, 15),
            Size = new Size(400, 85)
        };

        var ok = new Button
        {
            Text = "Xác nhận",
            DialogResult = DialogResult.OK,
            Location = new Point(230, 115),
            Size = new Size(90, 32)
        };

        var cancel = new Button
        {
            Text = "Hủy",
            DialogResult = DialogResult.Cancel,
            Location = new Point(325, 115),
            Size = new Size(90, 32)
        };

        dialog.Controls.AddRange(new Control[] { input, ok, cancel });
        dialog.AcceptButton = ok;
        dialog.CancelButton = cancel;

        if (dialog.ShowDialog(this) != DialogResult.OK)
            return null;

        if (string.IsNullOrWhiteSpace(input.Text))
            throw new Exception("Vui lòng nhập lý do trả nhà cung cấp.");

        return input.Text.Trim();
    }

    private void ShowReturnPrintPreview()
    {
        if (dgvReturns.CurrentRow == null)
            throw new Exception("Vui lòng chọn phiếu trả nhà cung cấp.");

        int returnId = Convert.ToInt32(
            dgvReturns.CurrentRow.Cells["ma_phieu_tra_ncc"].Value);

        using var conn = GetConnection();
        conn.Open();

        // Lấy thông tin phiếu trả
        using (var cmd = new SqlCommand(@"
        SELECT
            pt.ma_phieu_tra_ncc,
            pt.ma_bien_ban_hang_loi,
            pt.ma_phieu_nhap,
            pt.ngay_tra,
            pt.ly_do_tra,
            ncc.ten_ncc,
            nv.ho_ten AS nguoi_lap
        FROM PHIEU_TRA_NCC pt
        INNER JOIN NHA_CUNG_CAP ncc
            ON ncc.ma_ncc = pt.ma_ncc
        INNER JOIN NHAN_VIEN nv
            ON nv.ma_nhan_vien = pt.ma_nhan_vien
        WHERE pt.ma_phieu_tra_ncc = @id;", conn))
        {
            cmd.Parameters.Add("@id", SqlDbType.Int).Value = returnId;

            using var reader = cmd.ExecuteReader();

            if (!reader.Read())
                throw new Exception("Không tìm thấy thông tin phiếu trả.");

            printReturnCode = Convert.ToString(
                reader["ma_phieu_tra_ncc"]) ?? "";

            printReturnReportCode = Convert.ToString(
                reader["ma_bien_ban_hang_loi"]) ?? "";

            printReturnReceiptCode = Convert.ToString(
                reader["ma_phieu_nhap"]) ?? "";

            printReturnSupplier = Convert.ToString(
                reader["ten_ncc"]) ?? "";

            printReturnCreator = Convert.ToString(
                reader["nguoi_lap"]) ?? "";

            printReturnDate = Convert.ToDateTime(
                reader["ngay_tra"]).ToString("dd/MM/yyyy HH:mm");

            printReturnReason = Convert.ToString(
                reader["ly_do_tra"]) ?? "";
        }

        // Lấy danh sách sản phẩm trả
        using (var cmd = new SqlCommand(@"
        SELECT
            sp.sku,
            sp.ten_san_pham,
            ct.ma_lo_hang,
            ct.so_luong_tra,
            pnct.don_gia_nhap,
            CAST(
                ct.so_luong_tra * pnct.don_gia_nhap
                AS decimal(18,2)
            ) AS thanh_tien
        FROM CHI_TIET_HANG_LOI ct
        INNER JOIN SAN_PHAM sp
            ON sp.ma_san_pham = ct.ma_san_pham
        INNER JOIN CHI_TIET_PHIEU_NHAP pnct
            ON pnct.ma_chi_tiet_phieu_nhap =
               ct.ma_chi_tiet_phieu_nhap
        WHERE ct.ma_phieu_tra_ncc = @id
        ORDER BY ct.ma_chi_tiet_hang_loi;", conn))
        {
            cmd.Parameters.Add("@id", SqlDbType.Int).Value = returnId;

            printReturnDetails = new DataTable();

            using var adapter = new SqlDataAdapter(cmd);
            adapter.Fill(printReturnDetails);
        }

        if (printReturnDetails.Rows.Count == 0)
            throw new Exception("Phiếu trả không có sản phẩm.");

        printReturnRowIndex = 0;

        returnPrintDocument.PrintPage -= PrintReturnPage;
        returnPrintDocument.PrintPage += PrintReturnPage;

        returnPrintDocument.DocumentName =
            $"PhieuTraNCC_{returnId}";

        returnPrintDocument.DefaultPageSettings.PaperSize =
            new PaperSize("A4", 827, 1169);

        returnPrintDocument.DefaultPageSettings.Landscape = false;
        returnPrintDocument.DefaultPageSettings.Margins =
            new Margins(50, 50, 50, 50);

        using var preview = new PrintPreviewDialog
        {
            Document = returnPrintDocument,
            Width = 1100,
            Height = 800,
            StartPosition = FormStartPosition.CenterParent
        };

        preview.ShowDialog(this);
    }


    private void PrintReturnPage(object? sender, PrintPageEventArgs e)
    {
        if (printReturnDetails == null)
            return;

        Graphics g = e.Graphics;

        using var titleFont = new Font("Arial", 15, FontStyle.Bold);
        using var headingFont = new Font("Arial", 9, FontStyle.Bold);
        using var normalFont = new Font("Arial", 9);
        using var smallFont = new Font("Arial", 8);

        using var center = new StringFormat
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center,
            Trimming = StringTrimming.Word
        };

        using var left = new StringFormat
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Center,
            Trimming = StringTrimming.Word
        };

        int x = e.MarginBounds.Left;
        int width = e.MarginBounds.Width;
        int y = e.MarginBounds.Top;
        int bottom = e.MarginBounds.Bottom;

        bool firstPage = printReturnRowIndex == 0;

        if (firstPage)
        {
            g.DrawString(
                "HƯNG LONG MINI MART",
                headingFont,
                Brushes.Black,
                new RectangleF(x, y, width, 22),
                center);

            y += 30;

            g.DrawString(
                "PHIẾU TRẢ HÀNG NHÀ CUNG CẤP",
                titleFont,
                Brushes.Black,
                new RectangleF(x, y, width, 30),
                center);

            y += 45;

            g.DrawString(
                $"Mã phiếu trả: {printReturnCode}",
                normalFont, Brushes.Black, x, y);
            y += 20;

            g.DrawString(
                $"Mã biên bản hàng lỗi: {printReturnReportCode}",
                normalFont, Brushes.Black, x, y);
            y += 20;

            g.DrawString(
                $"Phiếu nhập liên quan: {printReturnReceiptCode}",
                normalFont, Brushes.Black, x, y);
            y += 20;

            g.DrawString(
                $"Nhà cung cấp: {printReturnSupplier}",
                normalFont, Brushes.Black, x, y);
            y += 20;

            g.DrawString(
                $"Ngày lập: {printReturnDate}",
                normalFont, Brushes.Black, x, y);
            y += 20;

            g.DrawString(
                $"Người lập: {printReturnCreator}",
                normalFont, Brushes.Black, x, y);
            y += 20;

            SizeF reasonSize = g.MeasureString(
                "Lý do trả: " + printReturnReason,
                normalFont,
                width);

            float reasonHeight = Math.Max(22, reasonSize.Height + 4);

            g.DrawString(
                "Lý do trả: " + printReturnReason,
                normalFont,
                Brushes.Black,
                new RectangleF(x, y, width, reasonHeight),
                left);

            y += (int)reasonHeight + 12;
        }
        else
        {
            g.DrawString(
                "PHIẾU TRẢ HÀNG NHÀ CUNG CẤP (TIẾP THEO)",
                headingFont,
                Brushes.Black,
                new RectangleF(x, y, width, 25),
                center);

            y += 35;
        }

        int[] columnWidths =
        {
        65,
        145,
        55,
        75,
        90,
        width - 430
    };

        string[] headers =
        {
        "SKU",
        "Tên sản phẩm",
        "Mã lô",
        "SL trả",
        "Đơn giá",
        "Thành tiền"
    };

        int headerHeight = 35;
        int rowHeight = 42;

        int currentX = x;

        for (int i = 0; i < headers.Length; i++)
        {
            DrawPrintCell(
                g,
                headers[i],
                headingFont,
                currentX,
                y,
                columnWidths[i],
                headerHeight,
                center);

            currentX += columnWidths[i];
        }

        y += headerHeight;

        // Dành chỗ cho tổng tiền và 3 khu vực chữ ký
        const int footerReserve = 165;

        while (printReturnRowIndex < printReturnDetails.Rows.Count)
        {
            if (y + rowHeight > bottom - footerReserve)
            {
                e.HasMorePages = true;
                return;
            }

            DataRow row = printReturnDetails.Rows[printReturnRowIndex];

            string[] values =
            {
            Convert.ToString(row["sku"]) ?? "",
            Convert.ToString(row["ten_san_pham"]) ?? "",
            Convert.ToString(row["ma_lo_hang"]) ?? "",
            Convert.ToDecimal(row["so_luong_tra"]).ToString("N3"),
            Convert.ToDecimal(row["don_gia_nhap"]).ToString("N0"),
            Convert.ToDecimal(row["thanh_tien"]).ToString("N0")
        };

            currentX = x;

            for (int i = 0; i < values.Length; i++)
            {
                DrawPrintCell(
                    g,
                    values[i],
                    smallFont,
                    currentX,
                    y,
                    columnWidths[i],
                    rowHeight,
                    i >= 3 ? center : left);

                currentX += columnWidths[i];
            }

            y += rowHeight;
            printReturnRowIndex++;
        }

        // Tính tổng giá trị hàng trả
        decimal total = 0;

        foreach (DataRow row in printReturnDetails.Rows)
        {
            total += Convert.ToDecimal(row["thanh_tien"]);
        }

        y += 15;

        g.DrawLine(Pens.Black, x, y, x + width, y);
        y += 12;

        g.DrawString(
            $"TỔNG GIÁ TRỊ HÀNG TRẢ: {total:N0} VNĐ",
            headingFont,
            Brushes.Black,
            new RectangleF(x, y, width, 25),
            left);

        y += 55;

        // KHU VỰC CHỮ KÝ: 3 CỘT
        int signatureWidth = width / 3;

        string[] signatureTitles =
        {
        "NGƯỜI LẬP PHIẾU",
        "ĐẠI DIỆN NHÀ CUNG CẤP",
        "QUẢN LÝ SIÊU THỊ"
    };

        for (int i = 0; i < signatureTitles.Length; i++)
        {
            int columnX = x + i * signatureWidth;
            int currentWidth = i == 2
                ? width - signatureWidth * 2
                : signatureWidth;

            g.DrawString(
                signatureTitles[i],
                headingFont,
                Brushes.Black,
                new RectangleF(columnX, y, currentWidth, 25),
                center);

            g.DrawString(
                "(Ký và ghi rõ họ tên)",
                smallFont,
                Brushes.Black,
                new RectangleF(columnX, y + 22, currentWidth, 20),
                center);
        }

        e.HasMorePages = false;
    }


    private void LoadReturns()
    {
        try
        {
            using var conn = GetConnection();
            using var cmd = new SqlCommand(@"
                SELECT
                    pt.ma_phieu_tra_ncc,
                    pt.ma_bien_ban_hang_loi,
                    pt.ma_phieu_nhap,
                    ncc.ten_ncc,
                    nv.ho_ten AS nguoi_lap,
                    pt.ngay_tra,
                    CASE pt.trang_thai
                        WHEN 'ChoXuLy' THEN N'Chờ xử lý'
                        WHEN 'DaGuiNCC' THEN N'Đã gửi NCC'
                        WHEN 'DaXacNhan' THEN N'Đã xác nhận'
                        WHEN 'DaHuy' THEN N'Đã hủy'
                        ELSE pt.trang_thai
                    END AS trang_thai,
                    pt.ly_do_tra
                FROM PHIEU_TRA_NCC pt
                INNER JOIN NHA_CUNG_CAP ncc
                    ON ncc.ma_ncc = pt.ma_ncc
                INNER JOIN NHAN_VIEN nv
                    ON nv.ma_nhan_vien = pt.ma_nhan_vien
                ORDER BY pt.ngay_tra DESC, pt.ma_phieu_tra_ncc DESC;", conn);

            var table = new DataTable();
            using var adapter = new SqlDataAdapter(cmd);
            adapter.Fill(table);

            dgvReturns.DataSource = table;

            SetColumnHeader(dgvReturns, "ma_phieu_tra_ncc", "Mã phiếu trả");
            SetColumnHeader(dgvReturns, "ma_bien_ban_hang_loi", "Mã biên bản");
            SetColumnHeader(dgvReturns, "ma_phieu_nhap", "Mã phiếu nhập");
            SetColumnHeader(dgvReturns, "ten_ncc", "Nhà cung cấp");
            SetColumnHeader(dgvReturns, "nguoi_lap", "Người lập");
            SetColumnHeader(dgvReturns, "ngay_tra", "Ngày lập");
            SetColumnHeader(dgvReturns, "trang_thai", "Trạng thái");
            SetColumnHeader(dgvReturns, "ly_do_tra", "Lý do trả");

            LoadReturnDetails();
        }
        catch (Exception ex)
        {
            ShowError("Không tải được danh sách phiếu trả.", ex);
        }
    }

    private void LoadReturnDetails()
    {
        if (dgvReturns.CurrentRow == null)
        {
            dgvReturnDetails.DataSource = null;
            return;
        }

        try
        {
            int returnId = Convert.ToInt32(
                dgvReturns.CurrentRow.Cells["ma_phieu_tra_ncc"].Value);

            using var conn = GetConnection();
            using var cmd = new SqlCommand(@"
                SELECT
                    ct.ma_chi_tiet_hang_loi,
                    sp.sku,
                    sp.ten_san_pham,
                    ct.so_luong_hang_loi,
                    ct.so_luong_tra,
                    pnct.don_gia_nhap,
                    CAST(ct.so_luong_tra * pnct.don_gia_nhap AS decimal(18,2))
                        AS thanh_tien
                FROM CHI_TIET_HANG_LOI ct
                INNER JOIN SAN_PHAM sp
                    ON sp.ma_san_pham = ct.ma_san_pham
                INNER JOIN CHI_TIET_PHIEU_NHAP pnct
                    ON pnct.ma_chi_tiet_phieu_nhap =
                       ct.ma_chi_tiet_phieu_nhap
                WHERE ct.ma_phieu_tra_ncc = @id
                ORDER BY ct.ma_chi_tiet_hang_loi;", conn);

            cmd.Parameters.Add("@id", SqlDbType.Int).Value = returnId;

            var table = new DataTable();
            using var adapter = new SqlDataAdapter(cmd);
            adapter.Fill(table);

            dgvReturnDetails.DataSource = table;

            SetColumnHeader(dgvReturnDetails, "ma_chi_tiet_hang_loi", "Mã chi tiết lỗi");
            SetColumnHeader(dgvReturnDetails, "sku", "SKU");
            SetColumnHeader(dgvReturnDetails, "ten_san_pham", "Tên sản phẩm");
            SetColumnHeader(dgvReturnDetails, "so_luong_hang_loi", "Số lượng lỗi");
            SetColumnHeader(dgvReturnDetails, "so_luong_tra", "Số lượng trả");
            SetColumnHeader(dgvReturnDetails, "don_gia_nhap", "Đơn giá nhập");
            SetColumnHeader(dgvReturnDetails, "thanh_tien", "Thành tiền");
        }
        catch (Exception ex)
        {
            ShowError("Không tải được chi tiết phiếu trả.", ex);
        }
    }

    private void ConfirmSupplierReturn()
    {
        try
        {
            if (dgvReturns.CurrentRow == null)
                throw new Exception("Vui lòng chọn phiếu trả nhà cung cấp.");

            int returnId = Convert.ToInt32(
                dgvReturns.CurrentRow.Cells["ma_phieu_tra_ncc"].Value);

            if (MessageBox.Show(
                "Xác nhận nhà cung cấp đã nhận hàng trả?",
                "Xác nhận",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            ExecuteProcedure(
                "sp_XacNhanTraNCC",
                cmd =>
                {
                    cmd.Parameters.Add("@ma_phieu_tra_ncc", SqlDbType.Int).Value = returnId;
                    cmd.Parameters.Add("@ma_nhan_vien", SqlDbType.Int).Value =
                        currentUser.MaNhanVien;
                });

            MessageBox.Show("Xác nhận trả nhà cung cấp thành công.");
            LoadReturns();
        }
        catch (Exception ex)
        {
            ShowError("Không thể xác nhận trả nhà cung cấp.", ex);
        }
    }

    private void ExecuteProcedure(
        string procedureName,
        Action<SqlCommand> addParameters)
    {
        using var conn = GetConnection();
        using var cmd = new SqlCommand(procedureName, conn);

        cmd.CommandType = CommandType.StoredProcedure;
        addParameters(cmd);

        conn.Open();
        cmd.ExecuteNonQuery();
    }

    private void SetColumnHeader(
        DataGridView grid, string columnName, string header)
    {
        if (grid.Columns.Contains(columnName))
            grid.Columns[columnName]!.HeaderText = header;
    }

    private void ShowError(string message, Exception ex)
    {
        MessageBox.Show(
            $"{message}\n\nChi tiết: {ex.Message}",
            "Lỗi",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error);
    }
}
