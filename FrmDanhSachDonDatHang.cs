
using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Windows.Forms;

namespace QuanLySieuThi;

public class FrmDanhSachDonDatHang : Form
{
    private DataGridView dgvDonHang = new();
    private DataGridView dgvChiTiet = new();
    private DataGridView dgvPhieuNhap = new();
    private DataGridView dgvChiTietPhieuNhap = new();

    private Label lblTieuDe = new();
    private Button btnXemDonHang = new();
    public FrmDanhSachDonDatHang()
    {
        Text = "Danh sách đơn đặt hàng";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(1100, 700);
        MinimumSize = new Size(900, 550);
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9.5F);

        TaoGiaoDien();

        Load += (s, e) => LoadDonHang();
    }

    // =====================================================
    // TẠO GIAO DIỆN
    // =====================================================

    private void TaoGiaoDien()
    {
        var pnlTop = new Panel
        {
            Dock = DockStyle.Top,
            Height = 55
        };

        lblTieuDe.Text = "DANH SÁCH ĐƠN ĐẶT HÀNG";
        lblTieuDe.Font = new Font("Segoe UI", 13, FontStyle.Bold);
        lblTieuDe.AutoSize = true;
        lblTieuDe.Location = new Point(15, 12);

        btnXemDonHang.Text = "Xem đơn đặt hàng";
        btnXemDonHang.Size = new Size(165, 34);
        btnXemDonHang.Location = new Point(0, 8);
        btnXemDonHang.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnXemDonHang.BackColor = Color.FromArgb(23, 107, 53);
        btnXemDonHang.ForeColor = Color.White;
        btnXemDonHang.FlatStyle = FlatStyle.Flat;
        btnXemDonHang.FlatAppearance.BorderSize = 0;
        btnXemDonHang.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
        btnXemDonHang.Click += BtnXemDonHang_Click;

        Button btnTaiLai = new()
        {
            Text = "Tải lại",
            Size = new Size(100, 34),
            Location = new Point(0, 8),
            Anchor = AnchorStyles.Top | AnchorStyles.Right
        };

        btnTaiLai.Click += (s, e) => LoadDonHang();

        // TỰ ĐỘNG CĂN VỊ TRÍ CÁC NÚT
        void CanChinhNut()
        {
            btnTaiLai.Location = new Point(
                pnlTop.ClientSize.Width - btnTaiLai.Width - 15, 8);

            btnXemDonHang.Location = new Point(
                btnTaiLai.Left - btnXemDonHang.Width - 10, 8);
        }

        pnlTop.Resize += (s, e) => CanChinhNut();
        CanChinhNut();

        pnlTop.Controls.Add(lblTieuDe);
        pnlTop.Controls.Add(btnXemDonHang);
        pnlTop.Controls.Add(btnTaiLai);

        pnlTop.BringToFront();

        // BẢNG DANH SÁCH ĐƠN ĐẶT HÀNG

        var lblDon = new Label
        {
            Text = "Danh sách đơn đặt hàng",
            Dock = DockStyle.Top,
            Height = 28,
            Font = new Font("Segoe UI", 10, FontStyle.Bold),
            Padding = new Padding(10, 5, 0, 0)
        };

        dgvDonHang.Dock = DockStyle.Fill;
        dgvDonHang.ReadOnly = true;
        dgvDonHang.AllowUserToAddRows = false;
        dgvDonHang.AllowUserToDeleteRows = false;
        dgvDonHang.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;
        dgvDonHang.SelectionMode =
            DataGridViewSelectionMode.FullRowSelect;
        dgvDonHang.MultiSelect = false;
        dgvDonHang.RowHeadersVisible = false;
        dgvDonHang.BackgroundColor = Color.White;
        dgvDonHang.SelectionChanged += DgvDonHang_SelectionChanged;

        var pnlDanhSach = new Panel
        {
            Dock = DockStyle.Fill
        };

        pnlDanhSach.Controls.Add(dgvDonHang);
        pnlDanhSach.Controls.Add(lblDon);

        // TAB CHI TIẾT ĐƠN ĐẶT HÀNG

        var tabChiTiet = new TabPage("Chi tiết đơn đặt hàng");

        dgvChiTiet.Dock = DockStyle.Fill;
        dgvChiTiet.ReadOnly = true;
        dgvChiTiet.AllowUserToAddRows = false;
        dgvChiTiet.AllowUserToDeleteRows = false;
        dgvChiTiet.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;
        dgvChiTiet.RowHeadersVisible = false;
        dgvChiTiet.BackgroundColor = Color.White;

        tabChiTiet.Controls.Add(dgvChiTiet);

        // TAB LỊCH SỬ NHẬP HÀNG

        var tabLichSu = new TabPage("Lịch sử nhập hàng");

        var lblPhieuNhap = new Label
        {
            Text = "Danh sách phiếu nhập thuộc đơn hàng",
            Dock = DockStyle.Top,
            Height = 28,
            Font = new Font("Segoe UI", 10, FontStyle.Bold),
            Padding = new Padding(10, 5, 0, 0)
        };

        dgvPhieuNhap.Dock = DockStyle.Fill;
        dgvPhieuNhap.ReadOnly = true;
        dgvPhieuNhap.AllowUserToAddRows = false;
        dgvPhieuNhap.AllowUserToDeleteRows = false;
        dgvPhieuNhap.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;
        dgvPhieuNhap.SelectionMode =
            DataGridViewSelectionMode.FullRowSelect;
        dgvPhieuNhap.MultiSelect = false;
        dgvPhieuNhap.RowHeadersVisible = false;
        dgvPhieuNhap.BackgroundColor = Color.White;
        dgvPhieuNhap.SelectionChanged += DgvPhieuNhap_SelectionChanged;

        var pnlPhieuNhap = new Panel
        {
            Dock = DockStyle.Fill
        };

        pnlPhieuNhap.Controls.Add(dgvPhieuNhap);
        pnlPhieuNhap.Controls.Add(lblPhieuNhap);

        var lblChiTietPhieuNhap = new Label
        {
            Text = "Chi tiết sản phẩm thực nhận",
            Dock = DockStyle.Top,
            Height = 28,
            Font = new Font("Segoe UI", 10, FontStyle.Bold),
            Padding = new Padding(10, 5, 0, 0)
        };

        dgvChiTietPhieuNhap.Dock = DockStyle.Fill;
        dgvChiTietPhieuNhap.ReadOnly = true;
        dgvChiTietPhieuNhap.AllowUserToAddRows = false;
        dgvChiTietPhieuNhap.AllowUserToDeleteRows = false;
        dgvChiTietPhieuNhap.AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill;
        dgvChiTietPhieuNhap.RowHeadersVisible = false;
        dgvChiTietPhieuNhap.BackgroundColor = Color.White;

        var pnlChiTietPhieuNhap = new Panel
        {
            Dock = DockStyle.Fill
        };

        pnlChiTietPhieuNhap.Controls.Add(dgvChiTietPhieuNhap);
        pnlChiTietPhieuNhap.Controls.Add(lblChiTietPhieuNhap);

        var splitLichSu = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Size = new Size(1000, 400),
            Orientation = Orientation.Horizontal,
            Panel1MinSize = 80,
            Panel2MinSize = 80,
            SplitterDistance = 180
        };

        splitLichSu.Panel1.Controls.Add(pnlPhieuNhap);
        splitLichSu.Panel2.Controls.Add(pnlChiTietPhieuNhap);

        tabLichSu.Controls.Add(splitLichSu);

        // TAB CONTROL

        var tabControl = new TabControl
        {
            Dock = DockStyle.Fill
        };

        tabControl.TabPages.Add(tabChiTiet);
        tabControl.TabPages.Add(tabLichSu);

        var pnlChiTiet = new Panel
        {
            Dock = DockStyle.Fill
        };

        pnlChiTiet.Controls.Add(tabControl);

        // CHIA KHU VỰC TRÊN VÀ DƯỚI

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Size = new Size(1000, 650),
            Orientation = Orientation.Horizontal,
            Panel1MinSize = 100,
            Panel2MinSize = 150,
            SplitterDistance = 320
        };

        split.Panel1.Controls.Add(pnlDanhSach);
        split.Panel2.Controls.Add(pnlChiTiet);

        Controls.Add(split);
        Controls.Add(pnlTop);
    }
    // =====================================================
    // XEM TRƯỚC ĐƠN ĐẶT HÀNG
    // =====================================================

    private void BtnXemDonHang_Click(object? sender, EventArgs e)
    {
        if (dgvDonHang.CurrentRow == null ||
            dgvDonHang.CurrentRow.IsNewRow)
        {
            MessageBox.Show(
                "Vui lòng chọn đơn đặt hàng cần xem.",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return;
        }

        object value = dgvDonHang.CurrentRow.Cells["Mã đơn"].Value;

        if (value == null || value == DBNull.Value)
            return;

        int maDon = Convert.ToInt32(value);

        using FrmXemDonDatHang frm = new(maDon);
        frm.ShowDialog(this);
    }
   

    // =====================================================
    // TẢI DANH SÁCH ĐƠN ĐẶT HÀNG
    // =====================================================

    private void LoadDonHang()
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();

            using SqlDataAdapter da = new(
                @"
                SELECT
                    ddh.ma_don_dat_hang AS [Mã đơn],
                    ncc.ten_ncc AS [Nhà cung cấp],
                    ISNULL(
                        CONVERT(NVARCHAR(30), ddh.ngay_du_kien_giao, 103),
                        N'Chưa xác định'
                    ) AS [Ngày dự kiến giao],
                    CASE ddh.trang_thai
                        WHEN 'ChoXuLy' THEN N'Chờ xử lý'
                        WHEN 'DaDatHang' THEN N'Đã đặt hàng'
                        WHEN 'DangGiao' THEN N'Đang giao hàng'
                        WHEN 'DaNhapMotPhan' THEN N'Đã nhập một phần'
                        WHEN 'DaNhapDu' THEN N'Đã nhập đủ'
                        WHEN 'DaHuy' THEN N'Đã hủy'
                        WHEN 'HoanThanh' THEN N'Hoàn thành'
                        ELSE ddh.trang_thai
                    END AS [Trạng thái],
                    ISNULL(ddh.ghi_chu, N'') AS [Ghi chú]
                FROM DON_DAT_HANG ddh
                INNER JOIN NHA_CUNG_CAP ncc
                    ON ddh.ma_ncc = ncc.ma_ncc
                ORDER BY ddh.ma_don_dat_hang DESC;",
                conn);

            DataTable dt = new();
            da.Fill(dt);

            dgvDonHang.DataSource = dt;

            dgvDonHang.AutoSizeColumnsMode =
                DataGridViewAutoSizeColumnsMode.Fill;

            if (dgvDonHang.Columns["Mã đơn"] != null)
                dgvDonHang.Columns["Mã đơn"].FillWeight = 8;

            if (dgvDonHang.Columns["Nhà cung cấp"] != null)
                dgvDonHang.Columns["Nhà cung cấp"].FillWeight = 30;

            if (dgvDonHang.Columns["Ngày dự kiến giao"] != null)
                dgvDonHang.Columns["Ngày dự kiến giao"].FillWeight = 18;

            if (dgvDonHang.Columns["Trạng thái"] != null)
                dgvDonHang.Columns["Trạng thái"].FillWeight = 18;

            if (dgvDonHang.Columns["Ghi chú"] != null)
                dgvDonHang.Columns["Ghi chú"].FillWeight = 26;

            if (dt.Rows.Count == 0)
            {
                dgvChiTiet.DataSource = null;
                dgvPhieuNhap.DataSource = null;
                dgvChiTietPhieuNhap.DataSource = null;

                MessageBox.Show(
                    "Chưa có đơn đặt hàng nào được lưu.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                return;
            }

            dgvDonHang.ClearSelection();
            dgvDonHang.Rows[0].Selected = true;
            dgvDonHang.CurrentCell =
                dgvDonHang.Rows[0].Cells[0];

            int maDon = Convert.ToInt32(dt.Rows[0]["Mã đơn"]);

            LoadChiTietDonHang(maDon);
            LoadPhieuNhap(maDon);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được danh sách đơn đặt hàng.\n" +
                ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =====================================================
    // SỰ KIỆN CHỌN ĐƠN ĐẶT HÀNG
    // =====================================================

    private void DgvDonHang_SelectionChanged(
        object? sender,
        EventArgs e)
    {
        if (dgvDonHang.CurrentRow == null ||
            dgvDonHang.CurrentRow.IsNewRow)
            return;

        object value =
            dgvDonHang.CurrentRow.Cells["Mã đơn"].Value;

        if (value == null || value == DBNull.Value)
            return;

        int maDon = Convert.ToInt32(value);

        LoadChiTietDonHang(maDon);
        LoadPhieuNhap(maDon);
    }

    // =====================================================
    // TẢI CHI TIẾT ĐƠN ĐẶT HÀNG
    // =====================================================

    private void LoadChiTietDonHang(int maDon)
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();

            using SqlDataAdapter da = new(
                @"
                SELECT
                    sp.ten_san_pham AS [Sản phẩm],
                    ct.so_luong_dat AS [Số lượng đặt],
                    ct.don_gia_dat AS [Đơn giá dự kiến],
                    ct.so_luong_dat * ct.don_gia_dat AS [Thành tiền],
                    ct.ghi_chu AS [Ghi chú]
                FROM CHI_TIET_DON_DAT_HANG ct
                INNER JOIN SAN_PHAM sp
                    ON ct.ma_san_pham = sp.ma_san_pham
                WHERE ct.ma_don_dat_hang = @ma_don
                ORDER BY sp.ten_san_pham;",
                conn);

            da.SelectCommand!.Parameters.Add(
                "@ma_don", SqlDbType.Int).Value = maDon;

            DataTable dt = new();
            da.Fill(dt);

            dgvChiTiet.DataSource = dt;

            foreach (string column in new[]
            {
                "Đơn giá dự kiến",
                "Thành tiền"
            })
            {
                if (dgvChiTiet.Columns[column] != null)
                {
                    dgvChiTiet.Columns[column]
                        .DefaultCellStyle.Format = "N0";
                }
            }

            if (dgvChiTiet.Columns["Số lượng đặt"] != null)
            {
                dgvChiTiet.Columns["Số lượng đặt"]
                    .DefaultCellStyle.Format = "N3";
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được chi tiết đơn đặt hàng.\n" +
                ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =====================================================
    // TẢI LỊCH SỬ PHIẾU NHẬP
    // =====================================================

    private void LoadPhieuNhap(int maDon)
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();

            using SqlDataAdapter da = new(
                @"
                SELECT
                    pn.ma_phieu_nhap AS [Mã phiếu nhập],
                    pn.ngay_nhap AS [Ngày nhập],
                    ISNULL(pn.so_chung_tu_ncc, N'') AS [Số chứng từ NCC],
                    pn.trang_thai AS [Trạng thái],
                    ISNULL(pn.ghi_chu, N'') AS [Ghi chú]
                FROM PHIEU_NHAP pn
                WHERE pn.ma_don_dat_hang = @ma_don
                ORDER BY pn.ma_phieu_nhap DESC;",
                conn);

            da.SelectCommand!.Parameters.Add(
                "@ma_don", SqlDbType.Int).Value = maDon;

            DataTable dt = new();
            da.Fill(dt);

            dgvPhieuNhap.DataSource = dt;

            if (dgvPhieuNhap.Columns["Ngày nhập"] != null)
            {
                dgvPhieuNhap.Columns["Ngày nhập"]
                    .DefaultCellStyle.Format = "dd/MM/yyyy HH:mm";
            }

            if (dt.Rows.Count == 0)
            {
                dgvChiTietPhieuNhap.DataSource = null;
                return;
            }

            dgvPhieuNhap.ClearSelection();
            dgvPhieuNhap.Rows[0].Selected = true;
            dgvPhieuNhap.CurrentCell =
                dgvPhieuNhap.Rows[0].Cells[0];

            int maPhieu =
                Convert.ToInt32(dt.Rows[0]["Mã phiếu nhập"]);

            LoadChiTietPhieuNhap(maPhieu);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được lịch sử nhập hàng.\n" +
                ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =====================================================
    // SỰ KIỆN CHỌN PHIẾU NHẬP
    // =====================================================

    private void DgvPhieuNhap_SelectionChanged(
        object? sender,
        EventArgs e)
    {
        if (dgvPhieuNhap.CurrentRow == null ||
            dgvPhieuNhap.CurrentRow.IsNewRow)
            return;

        object value =
            dgvPhieuNhap.CurrentRow.Cells["Mã phiếu nhập"].Value;

        if (value == null || value == DBNull.Value)
            return;

        LoadChiTietPhieuNhap(Convert.ToInt32(value));
    }

    // =====================================================
    // TẢI CHI TIẾT PHIẾU NHẬP
    // =====================================================

    private void LoadChiTietPhieuNhap(int maPhieu)
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();

            using SqlDataAdapter da = new(
                @"
                SELECT
                    sp.ten_san_pham AS [Sản phẩm],
                    ct.so_luong_thuc_nhan AS [Số lượng thực nhận],
                    ct.don_gia_nhap AS [Đơn giá nhập],
                    ct.thanh_tien AS [Thành tiền]
                FROM CHI_TIET_PHIEU_NHAP ct
                INNER JOIN SAN_PHAM sp
                    ON ct.ma_san_pham = sp.ma_san_pham
                WHERE ct.ma_phieu_nhap = @ma_phieu
                ORDER BY sp.ten_san_pham;",
                conn);

            da.SelectCommand!.Parameters.Add(
                "@ma_phieu", SqlDbType.Int).Value = maPhieu;

            DataTable dt = new();
            da.Fill(dt);

            dgvChiTietPhieuNhap.DataSource = dt;

            if (dgvChiTietPhieuNhap.Columns["Số lượng thực nhận"] != null)
            {
                dgvChiTietPhieuNhap.Columns["Số lượng thực nhận"]
                    .DefaultCellStyle.Format = "N3";
            }

            foreach (string column in new[]
            {
                "Đơn giá nhập",
                "Thành tiền"
            })
            {
                if (dgvChiTietPhieuNhap.Columns[column] != null)
                {
                    dgvChiTietPhieuNhap.Columns[column]
                        .DefaultCellStyle.Format = "N0";
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được chi tiết phiếu nhập.\n" +
                ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
}
