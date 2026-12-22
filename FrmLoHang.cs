
using System.Data;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmLoHang : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly TextBox txtTimKiem = new();
    private readonly ComboBox cboTrangThai = new();
    private readonly Button btnTimKiem = new();
    private readonly Button btnLamMoi = new();
    private readonly DataGridView dgvLoHang = new();
    private readonly Label lblSoLuong = new();

    public FrmLoHang(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "QUẢN LÝ LÔ HÀNG && HẠN SỬ DỤNG";
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9F);
        Dock = DockStyle.Fill;

        BuildInterface();

        Load += (_, _) =>
        {
            if (currentUser.TenVaiTro != "QuanTriVien"
                && currentUser.TenVaiTro != "NhanVienKho")
            {
                MessageBox.Show(
                    "Tài khoản không có quyền truy cập chức năng này.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                return;
            }

            LoadLots();
        };
    }

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = Color.White,
            Padding = new Padding(12)
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 75));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        Controls.Add(root);

        var header = new Label
        {
            Text = "QUẢN LÝ LÔ HÀNG & HẠN SỬ DỤNG",
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI", 15F, FontStyle.Bold),
            ForeColor = Color.FromArgb(30, 85, 55),
            TextAlign = ContentAlignment.MiddleLeft
        };

        root.Controls.Add(header, 0, 0);

        var filterPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 12, 0, 5),
            BackColor = Color.White
        };

        filterPanel.Controls.Add(new Label
        {
            Text = "Tìm kiếm:",
            AutoSize = true,
            Margin = new Padding(0, 9, 6, 0)
        });

        txtTimKiem.Width = 240;
        txtTimKiem.PlaceholderText = "Tên sản phẩm, mã lô, phiếu nhập...";
        txtTimKiem.Margin = new Padding(0, 3, 15, 0);
        txtTimKiem.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                LoadLots();
                e.SuppressKeyPress = true;
            }
        };

        filterPanel.Controls.Add(txtTimKiem);

        filterPanel.Controls.Add(new Label
        {
            Text = "Trạng thái:",
            AutoSize = true,
            Margin = new Padding(0, 9, 6, 0)
        });

        cboTrangThai.DropDownStyle = ComboBoxStyle.DropDownList;
        cboTrangThai.Width = 180;
        cboTrangThai.Margin = new Padding(0, 3, 12, 0);

        cboTrangThai.Items.AddRange(new object[]
        {
            "Tất cả",
            "Còn hạn",
            "Sắp hết hạn",
            "Đã hết hạn",
            "Chưa có HSD",
            "Hết hàng"
        });

        cboTrangThai.SelectedIndex = 0;
        filterPanel.Controls.Add(cboTrangThai);

        btnTimKiem.Text = "Tìm kiếm";
        btnTimKiem.Width = 95;
        btnTimKiem.Height = 32;
        btnTimKiem.Margin = new Padding(0, 2, 8, 0);
        btnTimKiem.Click += (_, _) => LoadLots();
        filterPanel.Controls.Add(btnTimKiem);

        btnLamMoi.Text = "Làm mới";
        btnLamMoi.Width = 85;
        btnLamMoi.Height = 32;
        btnLamMoi.Margin = new Padding(0, 2, 8, 0);
        btnLamMoi.Click += (_, _) =>
        {
            txtTimKiem.Clear();
            cboTrangThai.SelectedIndex = 0;
            LoadLots();
        };

        filterPanel.Controls.Add(btnLamMoi);

        root.Controls.Add(filterPanel, 0, 1);

        var dataPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White
        };

        dgvLoHang.Dock = DockStyle.Fill;
        dgvLoHang.ReadOnly = true;
        dgvLoHang.AllowUserToAddRows = false;
        dgvLoHang.AllowUserToDeleteRows = false;
        dgvLoHang.AllowUserToResizeRows = false;
        dgvLoHang.MultiSelect = false;
        dgvLoHang.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        dgvLoHang.AutoGenerateColumns = false;
        dgvLoHang.BackgroundColor = Color.White;
        dgvLoHang.BorderStyle = BorderStyle.FixedSingle;
        dgvLoHang.RowHeadersVisible = false;
        dgvLoHang.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        dgvLoHang.ColumnHeadersHeight = 38;
        dgvLoHang.RowTemplate.Height = 34;
        dgvLoHang.EnableHeadersVisualStyles = false;

        dgvLoHang.ColumnHeadersDefaultCellStyle.BackColor =
            Color.FromArgb(30, 85, 55);
        dgvLoHang.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        dgvLoHang.ColumnHeadersDefaultCellStyle.Font =
            new Font("Segoe UI", 9F, FontStyle.Bold);

        dgvLoHang.DefaultCellStyle.Font = new Font("Segoe UI", 9F);
        dgvLoHang.DefaultCellStyle.SelectionBackColor =
            Color.FromArgb(218, 239, 225);
        dgvLoHang.DefaultCellStyle.SelectionForeColor = Color.Black;

        AddColumn("ma_lo_hang", "Mã lô", 55);
        AddColumn("ten_san_pham", "Tên sản phẩm", 160);
        AddColumn("ma_lo_ncc", "Mã lô NCC", 90);
        AddColumn("ma_phieu_nhap", "Phiếu nhập", 75);
        AddColumn("ngay_nhap", "Ngày nhập", 90, "dd/MM/yyyy");
        AddColumn("so_luong_nhap", "SL nhập", 75, "N3");
        AddColumn("so_luong_con_lai", "SL còn lại", 85, "N3");
        AddColumn("ngay_san_xuat", "Ngày sản xuất", 95, "dd/MM/yyyy");
        AddColumn("han_su_dung", "Hạn sử dụng", 95, "dd/MM/yyyy");
        AddColumn("so_ngay_con_lai", "Số ngày còn lại", 85);
        AddColumn("trang_thai_lo", "Trạng thái", 105);

        lblSoLuong.Dock = DockStyle.Bottom;
        lblSoLuong.Height = 30;
        lblSoLuong.TextAlign = ContentAlignment.MiddleLeft;
        lblSoLuong.ForeColor = Color.FromArgb(80, 80, 80);
        lblSoLuong.Font = new Font("Segoe UI", 9F, FontStyle.Bold);

        dataPanel.Controls.Add(dgvLoHang);
        dataPanel.Controls.Add(lblSoLuong);

        root.Controls.Add(dataPanel, 0, 2);
    }

    private void AddColumn(
        string property,
        string header,
        float fillWeight,
        string format = "")
    {
        var column = new DataGridViewTextBoxColumn
        {
            Name = property,
            DataPropertyName = property,
            HeaderText = header,
            FillWeight = fillWeight,
            SortMode = DataGridViewColumnSortMode.Automatic
        };

        if (!string.IsNullOrWhiteSpace(format))
            column.DefaultCellStyle.Format = format;

        dgvLoHang.Columns.Add(column);
    }

    private void LoadLots()
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();

            const string sql = @"
                WITH DanhSachLo AS
                (
                    SELECT
                        lh.ma_lo_hang,
                        sp.ten_san_pham,
                        lh.ma_lo_ncc,
                        pn.ma_phieu_nhap,
                        pn.ngay_nhap,
                        lh.so_luong_nhap,
                        lh.so_luong_con_lai,
                        lh.ngay_san_xuat,
                        lh.han_su_dung,

                        CASE
                            WHEN lh.so_luong_con_lai <= 0
                                THEN N'Hết hàng'

                            WHEN lh.han_su_dung IS NULL
                                THEN N'Chưa có HSD'

                            WHEN lh.han_su_dung < CAST(GETDATE() AS date)
                                THEN N'Đã hết hạn'

                            WHEN lh.han_su_dung <= DATEADD(
                                DAY, 30, CAST(GETDATE() AS date))
                                THEN N'Sắp hết hạn'

                            ELSE N'Còn hạn'
                        END AS trang_thai_lo,

                        CASE
                            WHEN lh.han_su_dung IS NULL THEN NULL
                            ELSE DATEDIFF(
                                DAY,
                                CAST(GETDATE() AS date),
                                lh.han_su_dung
                            )
                        END AS so_ngay_con_lai

                    FROM LO_HANG lh
                    INNER JOIN SAN_PHAM sp
                        ON lh.ma_san_pham = sp.ma_san_pham
                    INNER JOIN CHI_TIET_PHIEU_NHAP ct
                        ON lh.ma_chi_tiet_phieu_nhap =
                           ct.ma_chi_tiet_phieu_nhap
                    INNER JOIN PHIEU_NHAP pn
                        ON ct.ma_phieu_nhap = pn.ma_phieu_nhap
                )
                SELECT *
                FROM DanhSachLo
                WHERE
                    (
                        @TuKhoa = ''
                        OR ten_san_pham LIKE @TimKiem
                        OR ISNULL(ma_lo_ncc, '') LIKE @TimKiem
                        OR CAST(ma_lo_hang AS nvarchar(20)) LIKE @TimKiem
                        OR CAST(ma_phieu_nhap AS nvarchar(20)) LIKE @TimKiem
                    )
                    AND
                    (
                        @TrangThai = N'Tất cả'
                        OR trang_thai_lo = @TrangThai
                    )
                ORDER BY
                    CASE trang_thai_lo
                        WHEN N'Đã hết hạn' THEN 1
                        WHEN N'Sắp hết hạn' THEN 2
                        WHEN N'Chưa có HSD' THEN 3
                        WHEN N'Còn hạn' THEN 4
                        WHEN N'Hết hàng' THEN 5
                        ELSE 6
                    END,
                    han_su_dung ASC,
                    ma_lo_hang DESC;
            ";

            using SqlCommand cmd = new SqlCommand(sql, conn);

            string keyword = txtTimKiem.Text.Trim();

            cmd.Parameters.Add("@TuKhoa", SqlDbType.NVarChar, 100)
                .Value = keyword;

            cmd.Parameters.Add("@TimKiem", SqlDbType.NVarChar, 210)
                .Value = "%" + keyword + "%";

            cmd.Parameters.Add("@TrangThai", SqlDbType.NVarChar, 30)
                .Value = cboTrangThai.SelectedItem?.ToString() ?? "Tất cả";

            using SqlDataAdapter adapter = new SqlDataAdapter(cmd);

            DataTable table = new DataTable();
            adapter.Fill(table);

            dgvLoHang.DataSource = table;

            lblSoLuong.Text =
                $"Tổng số lô hàng tìm thấy: {table.Rows.Count}";

            HighlightRows();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách lô hàng.\n\n" + ex.Message,
                "Lỗi dữ liệu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void HighlightRows()
    {
        foreach (DataGridViewRow row in dgvLoHang.Rows)
        {
            string status =
                row.Cells["trang_thai_lo"].Value?.ToString() ?? "";

            switch (status)
            {
                case "Đã hết hạn":
                    row.Cells["trang_thai_lo"].Style.ForeColor = Color.DarkRed;
                    row.Cells["trang_thai_lo"].Style.Font =
                        new Font("Segoe UI", 9F, FontStyle.Bold);
                    break;

                case "Sắp hết hạn":
                    row.Cells["trang_thai_lo"].Style.ForeColor =
                        Color.DarkOrange;
                    row.Cells["trang_thai_lo"].Style.Font =
                        new Font("Segoe UI", 9F, FontStyle.Bold);
                    break;

                case "Chưa có HSD":
                    row.Cells["trang_thai_lo"].Style.ForeColor =
                        Color.Gray;
                    break;

                case "Hết hàng":
                    row.Cells["trang_thai_lo"].Style.ForeColor =
                        Color.DarkGray;
                    break;

                case "Còn hạn":
                    row.Cells["trang_thai_lo"].Style.ForeColor =
                        Color.DarkGreen;
                    break;
            }
        }
    }
}
