
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmCongNoNCC : Form
{
    private readonly AuthenticatedUser currentUser;

    private readonly DataGridView dgvCongNo = new();
    private readonly DataGridView dgvLichSu = new();

    private readonly TextBox txtTimKiem = new();
    private readonly Label lblTongNo = new();
    private readonly Label lblTongGiam = new();
    private readonly Label lblConNo = new();

    private DataTable? dtCongNo;

    public FrmCongNoNCC(AuthenticatedUser user)
    {
        currentUser = user;

        BuildInterface();

        Load += (_, _) => LoadCongNo();
    }

    private void BuildInterface()
    {
        Text = "Công nợ nhà cung cấp";
        BackColor = Color.FromArgb(246, 248, 250);
        Font = new Font("Segoe UI", 9F);
        Padding = new Padding(18);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 7,
            BackColor = BackColor
        };

        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 78));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 55));

        var lblTitle = new Label
        {
            Text = "CÔNG NỢ NHÀ CUNG CẤP",
            Font = new Font("Segoe UI", 17, FontStyle.Bold),
            ForeColor = Color.FromArgb(28, 70, 55),
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft
        };

        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(0, 5, 0, 0)
        };

        txtTimKiem.Width = 260;
        txtTimKiem.Height = 30;
        txtTimKiem.Font = new Font("Segoe UI", 10);
        txtTimKiem.PlaceholderText = "Tìm tên nhà cung cấp...";

        var btnTim = CreateButton("Tìm kiếm");
        var btnTaiLai = CreateButton("Tải lại");

        btnTim.Click += (_, _) => LoadCongNo();
        btnTaiLai.Click += (_, _) =>
        {
            txtTimKiem.Clear();
            LoadCongNo();
        };

        toolbar.Controls.Add(txtTimKiem);
        toolbar.Controls.Add(btnTim);
        toolbar.Controls.Add(btnTaiLai);

        var cards = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            WrapContents = false,
            Padding = new Padding(0, 5, 0, 5)
        };

        ConfigureSummaryLabel(lblTongNo, "NỢ PHÁT SINH");
        ConfigureSummaryLabel(lblTongGiam, "GIẢM NỢ DO TRẢ HÀNG");
        ConfigureSummaryLabel(lblConNo, "CÒN PHẢI TRẢ");

        cards.Controls.Add(lblTongNo);
        cards.Controls.Add(lblTongGiam);
        cards.Controls.Add(lblConNo);

        var lblDanhSach = CreateSectionLabel(
            "DANH SÁCH CÔNG NỢ NHÀ CUNG CẤP");

        var lblLichSu = CreateSectionLabel(
            "LỊCH SỬ GIAO DỊCH CỦA NHÀ CUNG CẤP ĐƯỢC CHỌN");

        ConfigureGrid(dgvCongNo);
        ConfigureGrid(dgvLichSu);

        root.Controls.Add(lblTitle, 0, 0);
        root.Controls.Add(toolbar, 0, 1);
        root.Controls.Add(cards, 0, 2);
        root.Controls.Add(lblDanhSach, 0, 3);
        root.Controls.Add(dgvCongNo, 0, 4);
        root.Controls.Add(lblLichSu, 0, 5);
        root.Controls.Add(dgvLichSu, 0, 6);

        Controls.Add(root);

        dgvCongNo.SelectionChanged += (_, _) =>
        {
            if (dgvCongNo.CurrentRow?.DataBoundItem is DataRowView row)
            {
                int maNcc = Convert.ToInt32(row["MaNCC"]);
                LoadLichSu(maNcc);
            }
        };
    }

    private Button CreateButton(string text)
    {
        return new Button
        {
            Text = text,
            Width = 95,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(35, 120, 85),
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 9, FontStyle.Bold),
            Margin = new Padding(8, 0, 0, 0),
            Cursor = Cursors.Hand
        };
    }

    private Label CreateSectionLabel(string text)
    {
        return new Label
        {
            Text = text,
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI", 10, FontStyle.Bold),
            ForeColor = Color.FromArgb(50, 75, 65),
            TextAlign = ContentAlignment.MiddleLeft
        };
    }

    private void ConfigureSummaryLabel(Label label, string title)
    {
        label.Text = title + "\n0 đ";
        label.Width = 235;
        label.Height = 62;
        label.Margin = new Padding(0, 0, 15, 0);
        label.Padding = new Padding(12, 5, 5, 5);
        label.BackColor = Color.White;
        label.ForeColor = Color.FromArgb(35, 90, 65);
        label.Font = new Font("Segoe UI", 10, FontStyle.Bold);
        label.TextAlign = ContentAlignment.MiddleLeft;
    }

    private void ConfigureGrid(DataGridView grid)
    {
        grid.Dock = DockStyle.Fill;
        grid.BackgroundColor = Color.White;
        grid.BorderStyle = BorderStyle.None;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.ReadOnly = true;
        grid.MultiSelect = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        grid.RowHeadersVisible = false;
        grid.AutoGenerateColumns = true;
        grid.EnableHeadersVisualStyles = false;

        grid.ColumnHeadersDefaultCellStyle.BackColor =
            Color.FromArgb(235, 242, 238);

        grid.ColumnHeadersDefaultCellStyle.ForeColor =
            Color.FromArgb(40, 65, 55);

        grid.ColumnHeadersDefaultCellStyle.Font =
            new Font("Segoe UI", 9, FontStyle.Bold);

        grid.DefaultCellStyle.Font =
            new Font("Segoe UI", 9);

        grid.DefaultCellStyle.SelectionBackColor =
            Color.FromArgb(215, 237, 225);

        grid.DefaultCellStyle.SelectionForeColor =
            Color.Black;

        grid.RowTemplate.Height = 32;
    }

    private void LoadCongNo()
    {
        try
        {
            using var connection = Database.GetConnection();

            string sql = @"
                SELECT
                    n.ma_ncc AS MaNCC,
                    n.ten_ncc AS NhaCungCap,

                    COALESCE(SUM(
                        CASE
                            WHEN g.loai_giao_dich = 'PhatSinhNo'
                            THEN g.so_tien ELSE 0
                        END
                    ), 0) AS NoPhatSinh,

                    COALESCE(SUM(
                        CASE
                            WHEN g.loai_giao_dich = 'GiamCongNo'
                            THEN g.so_tien ELSE 0
                        END
                    ), 0) AS NoGiam,

                    COALESCE(SUM(
                        CASE
                            WHEN g.loai_giao_dich = 'PhatSinhNo'
                                THEN g.so_tien
                            WHEN g.loai_giao_dich = 'GiamCongNo'
                                THEN -g.so_tien
                            ELSE 0
                        END
                    ), 0) AS ConPhaiTra

                FROM NHA_CUNG_CAP n

                LEFT JOIN GIAO_DICH_CONG_NO g
                    ON n.ma_ncc = g.ma_ncc

                WHERE n.ten_ncc LIKE @keyword

                GROUP BY n.ma_ncc, n.ten_ncc

                ORDER BY n.ten_ncc;";

            using var command = new SqlCommand(sql, connection);
            command.Parameters.AddWithValue(
                "@keyword", "%" + txtTimKiem.Text.Trim() + "%");

            using var adapter = new SqlDataAdapter(command);

            dtCongNo = new DataTable();
            adapter.Fill(dtCongNo);

            dgvCongNo.DataSource = dtCongNo;

            if (dgvCongNo.Columns.Contains("MaNCC"))
                dgvCongNo.Columns["MaNCC"].Visible = false;

            SetHeader("NhaCungCap", "Nhà cung cấp");
            SetHeader("NoPhatSinh", "Nợ phát sinh");
            SetHeader("NoGiam", "Giảm nợ do trả hàng");
            SetHeader("ConPhaiTra", "Còn phải trả");

            FormatMoney("NoPhatSinh", dgvCongNo);
            FormatMoney("NoGiam", dgvCongNo);
            FormatMoney("ConPhaiTra", dgvCongNo);

            decimal tongNo = 0;
            decimal tongGiam = 0;
            decimal conNo = 0;

            foreach (DataRow row in dtCongNo.Rows)
            {
                tongNo += Convert.ToDecimal(row["NoPhatSinh"]);
                tongGiam += Convert.ToDecimal(row["NoGiam"]);
                conNo += Convert.ToDecimal(row["ConPhaiTra"]);
            }

            lblTongNo.Text = $"NỢ PHÁT SINH\n{tongNo:N0} đ";
            lblTongGiam.Text = $"GIẢM NỢ DO TRẢ HÀNG\n{tongGiam:N0} đ";
            lblConNo.Text = $"CÒN PHẢI TRẢ\n{conNo:N0} đ";

            if (dgvCongNo.Rows.Count == 0)
                dgvLichSu.DataSource = null;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải công nợ:\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void LoadLichSu(int maNcc)
    {
        try
        {
            using var connection = Database.GetConnection();

            string sql = @"
                SELECT
                    g.ma_giao_dich_cong_no AS MaGiaoDich,
                    g.ngay_giao_dich AS NgayGiaoDich,
                    g.loai_giao_dich AS LoaiGiaoDich,
                    g.so_tien AS SoTien,
                    g.ma_phieu_nhap AS MaPhieuNhap,
                    g.ma_phieu_tra_ncc AS MaPhieuTra,
                    nv.ho_ten AS NhanVien,
                    g.ghi_chu AS GhiChu

                FROM GIAO_DICH_CONG_NO g

                LEFT JOIN NHAN_VIEN nv
                    ON g.ma_nhan_vien = nv.ma_nhan_vien

                WHERE g.ma_ncc = @maNcc

                ORDER BY g.ngay_giao_dich DESC;";

            using var command = new SqlCommand(sql, connection);
            command.Parameters.AddWithValue("@maNcc", maNcc);

            using var adapter = new SqlDataAdapter(command);

            var table = new DataTable();
            adapter.Fill(table);

            dgvLichSu.DataSource = table;

            SetHeaderHistory("MaGiaoDich", "Mã giao dịch");
            SetHeaderHistory("NgayGiaoDich", "Ngày giao dịch");
            SetHeaderHistory("LoaiGiaoDich", "Loại giao dịch");
            SetHeaderHistory("SoTien", "Số tiền");
            SetHeaderHistory("MaPhieuNhap", "Phiếu nhập");
            SetHeaderHistory("MaPhieuTra", "Phiếu trả");
            SetHeaderHistory("NhanVien", "Nhân viên");
            SetHeaderHistory("GhiChu", "Ghi chú");

            FormatMoney("SoTien", dgvLichSu);

            if (dgvLichSu.Columns.Contains("NgayGiaoDich"))
                dgvLichSu.Columns["NgayGiaoDich"]
                    .DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải lịch sử công nợ:\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void SetHeader(string column, string header)
    {
        if (dgvCongNo.Columns.Contains(column))
            dgvCongNo.Columns[column].HeaderText = header;
    }

    private void SetHeaderHistory(string column, string header)
    {
        if (dgvLichSu.Columns.Contains(column))
            dgvLichSu.Columns[column].HeaderText = header;
    }

    private void FormatMoney(string column, DataGridView grid)
    {
        if (grid.Columns.Contains(column))
        {
            grid.Columns[column].DefaultCellStyle.Format = "N0";
            grid.Columns[column].DefaultCellStyle.Alignment =
                DataGridViewContentAlignment.MiddleRight;
        }
    }
}
