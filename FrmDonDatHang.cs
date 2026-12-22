
using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmDonDatHang : Form
{
    private readonly AuthenticatedUser currentUser;

    private ComboBox cboNhaCungCap = new();
    private DateTimePicker dtpNgayDuKien = new();
    private TextBox txtGhiChu = new();

    private DataGridView dgvChiTiet = new();
    private DataGridView dgvSapHet = new();

    private Button btnLaySanPhamSapHet = new();
    private Button btnThemVaoDon = new();
    private Button btnXoaSanPham = new();
    private Button btnLuuDon = new();
    private Button btnXemDanhSach = new();

    private Label lblTongTien = new();
    private Label lblTrangThai = new();

    private DataTable dtChiTiet = new();
    private DataTable dtSapHet = new();

    private int maNCCDon = 0;
    private int maDonDaLuu = 0;

    public FrmDonDatHang(AuthenticatedUser user)
    {
        currentUser = user;

        Text = "Quản lý đơn đặt hàng";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1300, 800);
        MinimumSize = new Size(1050, 680);
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9.5F);

        TaoBangDuLieu();
        TaoGiaoDien();

        Load += FrmDonDatHang_Load;

    }

    // =====================================================
    // KHỞI TẠO DỮ LIỆU
    // =====================================================

    private void TaoBangDuLieu()
    {
        dtChiTiet.Columns.Add("MaSanPham", typeof(int));
        dtChiTiet.Columns.Add("TenSanPham", typeof(string));
        dtChiTiet.Columns.Add("SoLuong", typeof(decimal));
        dtChiTiet.Columns.Add("DonGia", typeof(decimal));
        dtChiTiet.Columns.Add("ThanhTien", typeof(decimal));
        dtChiTiet.Columns.Add("GhiChu", typeof(string));

        dtSapHet.Columns.Add("Chon", typeof(bool));
        dtSapHet.Columns.Add("MaSanPham", typeof(int));
        dtSapHet.Columns.Add("MaNCC", typeof(int));
        dtSapHet.Columns.Add("SKU", typeof(string));
        dtSapHet.Columns.Add("TenSanPham", typeof(string));
        dtSapHet.Columns.Add("SoLuongTon", typeof(decimal));
        dtSapHet.Columns.Add("TonKhoToiThieu", typeof(decimal));
        dtSapHet.Columns.Add("TenNCC", typeof(string));
        dtSapHet.Columns.Add("SoDienThoai", typeof(string));
        dtSapHet.Columns.Add("Email", typeof(string));
        dtSapHet.Columns.Add("DiaChi", typeof(string));
        dtSapHet.Columns.Add("GiaThamKhao", typeof(decimal));
        dtSapHet.Columns.Add("SoLuongDat", typeof(decimal));
        dtSapHet.Columns.Add("DonGiaDat", typeof(decimal));
    }

    private void FrmDonDatHang_Load(object? sender, EventArgs e)
    {
        LoadNhaCungCap();
    }

    private void LoadNhaCungCap()
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();
            using SqlDataAdapter da = new(
                @"SELECT ma_ncc, ten_ncc
                  FROM NHA_CUNG_CAP
                  ORDER BY ten_ncc",
                conn);

            DataTable dt = new();
            da.Fill(dt);

            DataRow tatCa = dt.NewRow();
            tatCa["ma_ncc"] = 0;
            tatCa["ten_ncc"] = "Tất cả nhà cung cấp";
            dt.Rows.InsertAt(tatCa, 0);

            cboNhaCungCap.DataSource = dt;
            cboNhaCungCap.DisplayMember = "ten_ncc";
            cboNhaCungCap.ValueMember = "ma_ncc";
            cboNhaCungCap.SelectedIndex = 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được danh sách nhà cung cấp.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =====================================================
    // GIAO DIỆN
    // =====================================================

    private void TaoGiaoDien()
    {
        // THÔNG TIN ĐƠN

        var pnlThongTin = new Panel
        {
            Dock = DockStyle.Top,
            Height = 105,
            Padding = new Padding(15),
            BackColor = Color.White
        };

        var lblNCC = new Label
        {
            Text = "Lọc nhà cung cấp:",
            Location = new Point(15, 20),
            AutoSize = true
        };

        cboNhaCungCap.Location = new Point(145, 15);
        cboNhaCungCap.Width = 300;
        cboNhaCungCap.DropDownStyle = ComboBoxStyle.DropDownList;
        cboNhaCungCap.SelectedIndexChanged += CboNhaCungCap_SelectedIndexChanged;

        var lblNgay = new Label
        {
            Text = "Ngày dự kiến giao:",
            Location = new Point(480, 20),
            AutoSize = true
        };

        dtpNgayDuKien.Location = new Point(615, 15);
        dtpNgayDuKien.Width = 180;
        dtpNgayDuKien.Format = DateTimePickerFormat.Short;
        dtpNgayDuKien.ShowCheckBox = true;
        dtpNgayDuKien.Checked = false;

        lblTrangThai.Text = "Trạng thái: Chưa tạo đơn";
        lblTrangThai.Location = new Point(15, 65);
        lblTrangThai.AutoSize = true;
        lblTrangThai.ForeColor = Color.FromArgb(80, 80, 80);

        pnlThongTin.Controls.AddRange(new Control[]
        {
            lblNCC, cboNhaCungCap, lblNgay,
            dtpNgayDuKien, lblTrangThai
        });

        // BẢNG SẢN PHẨM SẮP HẾT

        var pnlSapHet = new Panel
        {
            Dock = DockStyle.Top,
            Height = 300,
            Padding = new Padding(5),
            BackColor = Color.White
        };

        var pnlLoc = new Panel
        {
            Dock = DockStyle.Top,
            Height = 45,
            Padding = new Padding(5)
        };

        var lblGoiY = new Label
        {
            Text = "Danh sách sản phẩm sắp hết (nhập số lượng và giá đã thỏa thuận):",
            Location = new Point(10, 12),
            AutoSize = true
        };

        btnLaySanPhamSapHet.Text = "Lấy sản phẩm sắp hết";
        btnLaySanPhamSapHet.Location = new Point(650, 5);
        btnLaySanPhamSapHet.Size = new Size(180, 32);
        btnLaySanPhamSapHet.Click += BtnLaySanPhamSapHet_Click;

        btnThemVaoDon.Text = "Thêm sản phẩm đã chọn vào đơn";
        btnThemVaoDon.Location = new Point(840, 5);
        btnThemVaoDon.Size = new Size(240, 32);
        btnThemVaoDon.Click += BtnThemVaoDon_Click;

        pnlLoc.Controls.AddRange(new Control[]
        {
            lblGoiY, btnLaySanPhamSapHet, btnThemVaoDon
        });

        dgvSapHet.Dock = DockStyle.Fill;
        dgvSapHet.AllowUserToAddRows = false;
        dgvSapHet.AllowUserToDeleteRows = false;
        dgvSapHet.RowHeadersVisible = false;
        dgvSapHet.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        dgvSapHet.MultiSelect = false;
        dgvSapHet.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells;
        dgvSapHet.BackgroundColor = Color.White;
        dgvSapHet.DataSource = dtSapHet;

        ThemCotCheckBox("Chon", "Chọn", 55);
        ThemCotAn("MaSanPham");
        ThemCotAn("MaNCC");

        ThemCotText("SKU", "Mã SKU", 100, true);
        ThemCotText("TenSanPham", "Tên sản phẩm", 180, true);
        ThemCotText("SoLuongTon", "Tồn kho", 85, true, "N3");
        ThemCotText("TonKhoToiThieu", "Tồn tối thiểu", 100, true, "N3");
        ThemCotText("TenNCC", "Nhà cung cấp", 180, true);
        ThemCotText("SoDienThoai", "Số điện thoại", 115, true);
        ThemCotText("Email", "Email", 180, true);
        ThemCotText("DiaChi", "Địa chỉ", 180, true);
        ThemCotText("GiaThamKhao", "Giá tham khảo", 110, true, "N0");
        ThemCotText("SoLuongDat", "Số lượng đặt", 100, false, "N3");
        ThemCotText("DonGiaDat", "Giá đã thỏa thuận", 125, false, "N0");

        dgvSapHet.CurrentCellDirtyStateChanged += (s, e) =>
        {
            if (dgvSapHet.IsCurrentCellDirty)
                dgvSapHet.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };

        dgvSapHet.DataError += (s, e) => e.ThrowException = false;

        pnlSapHet.Controls.Add(dgvSapHet);
        pnlSapHet.Controls.Add(pnlLoc);

        // BẢNG CHI TIẾT ĐƠN

        dgvChiTiet.Dock = DockStyle.Fill;
        dgvChiTiet.AllowUserToAddRows = false;
        dgvChiTiet.AllowUserToDeleteRows = false;
        dgvChiTiet.AutoGenerateColumns = false;
        dgvChiTiet.RowHeadersVisible = false;
        dgvChiTiet.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        dgvChiTiet.MultiSelect = false;
        dgvChiTiet.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        dgvChiTiet.BackgroundColor = Color.White;
        dgvChiTiet.DataSource = dtChiTiet;

        dgvChiTiet.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "TenSanPham",
            HeaderText = "Sản phẩm",
            DataPropertyName = "TenSanPham",
            ReadOnly = true,
            FillWeight = 35
        });

        dgvChiTiet.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "SoLuong",
            HeaderText = "Số lượng đặt",
            DataPropertyName = "SoLuong",
            FillWeight = 15,
            DefaultCellStyle = new DataGridViewCellStyle { Format = "N3" }
        });

        dgvChiTiet.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "DonGia",
            HeaderText = "Đơn giá (VNĐ)",
            DataPropertyName = "DonGia",
            FillWeight = 20,
            DefaultCellStyle = new DataGridViewCellStyle { Format = "N0" }
        });

        dgvChiTiet.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "ThanhTien",
            HeaderText = "Thành tiền (VNĐ)",
            DataPropertyName = "ThanhTien",
            ReadOnly = true,
            FillWeight = 20,
            DefaultCellStyle = new DataGridViewCellStyle { Format = "N0" }
        });

        dgvChiTiet.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "GhiChu",
            HeaderText = "Ghi chú",
            DataPropertyName = "GhiChu",
            FillWeight = 20
        });

        dgvChiTiet.CellValueChanged += DgvChiTiet_CellValueChanged;
        dgvChiTiet.CellEndEdit += (s, e) =>
        {
            if (e.RowIndex >= 0)
                TinhThanhTien(e.RowIndex);
        };

        // KHU VỰC DƯỚI

        var pnlDuoi = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 155,
            Padding = new Padding(15),
            BackColor = Color.White
        };

        var lblGhiChu = new Label
        {
            Text = "Ghi chú:",
            Location = new Point(15, 8),
            AutoSize = true,
            Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
        };

        txtGhiChu.Multiline = true;
        txtGhiChu.Location = new Point(15, 30);
        txtGhiChu.Size = new Size(330, 55);
        txtGhiChu.ScrollBars = ScrollBars.Vertical;

        lblTongTien.Text = "Tổng tiền: 0 VNĐ";
        lblTongTien.AutoSize = true;
        lblTongTien.Location = new Point(375, 25);
        lblTongTien.Font = new Font("Segoe UI", 11, FontStyle.Bold);
        lblTongTien.ForeColor = Color.FromArgb(23, 107, 53);

        btnXoaSanPham.Text = "Xóa dòng";
        btnXoaSanPham.Location = new Point(15, 95);
        btnXoaSanPham.Size = new Size(110, 35);
        btnXoaSanPham.Click += BtnXoaSanPham_Click;

        btnLuuDon.Text = "Lưu đơn đặt hàng";
        btnLuuDon.Location = new Point(650, 25);
        btnLuuDon.Size = new Size(155, 40);
        btnLuuDon.BackColor = Color.FromArgb(23, 107, 53);
        btnLuuDon.ForeColor = Color.White;
        btnLuuDon.FlatStyle = FlatStyle.Flat;
        btnLuuDon.Click += BtnLuuDon_Click;
    
        btnXemDanhSach.Text = "Danh sách đơn";
        btnXemDanhSach.Location = new Point(965, 25);
        btnXemDanhSach.Size = new Size(150, 40);
        btnXemDanhSach.Click += (s, e) =>
        {
            using FrmDanhSachDonDatHang frm = new();
            frm.ShowDialog(this);
        };

        pnlDuoi.Controls.AddRange(new Control[]
{
    lblGhiChu, txtGhiChu, lblTongTien, btnXoaSanPham,
    btnLuuDon, btnXemDanhSach
});

        Controls.Add(dgvChiTiet);
        Controls.Add(pnlSapHet);
        Controls.Add(pnlDuoi);
        Controls.Add(pnlThongTin);
    }

    private void ThemCotCheckBox(string name, string header, int width)
    {
        dgvSapHet.Columns.Add(new DataGridViewCheckBoxColumn
        {
            Name = name,
            HeaderText = header,
            DataPropertyName = name,
            Width = width
        });
    }

    private void ThemCotAn(string name)
    {
        dgvSapHet.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = name,
            DataPropertyName = name,
            Visible = false
        });
    }

    private void ThemCotText(
        string name,
        string header,
        int width,
        bool readOnly,
        string format = "")
    {
        var col = new DataGridViewTextBoxColumn
        {
            Name = name,
            HeaderText = header,
            DataPropertyName = name,
            Width = width,
            ReadOnly = readOnly
        };

        if (!string.IsNullOrEmpty(format))
            col.DefaultCellStyle.Format = format;

        dgvSapHet.Columns.Add(col);
    }

    // =====================================================
    // LỌC NHÀ CUNG CẤP
    // =====================================================
    private void CapNhatDanhSachGoiY()
    {
        HashSet<int> maSanPhamDaThem = new();

        foreach (DataRow row in dtChiTiet.Rows)
        {
            maSanPhamDaThem.Add(
                Convert.ToInt32(row["MaSanPham"]));
        }

        string dieuKien = "";

        if (cboNhaCungCap.SelectedValue != null &&
            int.TryParse(
                cboNhaCungCap.SelectedValue.ToString(),
                out int maNCC) &&
            maNCC > 0)
        {
            dieuKien = "MaNCC = " + maNCC;
        }

        if (maSanPhamDaThem.Count > 0)
        {
            string danhSachMaSP =
                string.Join(",", maSanPhamDaThem);

            if (!string.IsNullOrEmpty(dieuKien))
                dieuKien += " AND ";

            dieuKien += "MaSanPham NOT IN (" + danhSachMaSP + ")";
        }

        dtSapHet.DefaultView.RowFilter = dieuKien;
    }
    private void CboNhaCungCap_SelectedIndexChanged(
        object? sender,
        EventArgs e)
    {
        if (cboNhaCungCap.SelectedValue == null ||
            !int.TryParse(cboNhaCungCap.SelectedValue.ToString(), out int maNCC))
            return;

        if (maNCC == 0)
            dtSapHet.DefaultView.RowFilter = "";
        else
            dtSapHet.DefaultView.RowFilter = "MaNCC = " + maNCC;
    }

    // =====================================================
    // TẢI TOÀN BỘ SẢN PHẨM SẮP HẾT
    // =====================================================

    private void BtnLaySanPhamSapHet_Click(object? sender, EventArgs e)
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();
            conn.Open();

            string sql = @"
                
WITH TonKho AS
(
    SELECT
        ma_san_pham,
        SUM(so_luong_con_lai) AS so_luong_ton
    FROM LO_HANG
    WHERE so_luong_con_lai > 0
    GROUP BY ma_san_pham
),
HangDaDat AS
(
    SELECT
        ddh.ma_ncc,
        ct.ma_san_pham,
        SUM(ct.so_luong_dat) AS tong_so_luong_dat
    FROM DON_DAT_HANG ddh
    INNER JOIN CHI_TIET_DON_DAT_HANG ct
        ON ct.ma_don_dat_hang = ddh.ma_don_dat_hang
    WHERE ddh.trang_thai IN
    (
        'ChoXuLy',
        'DaDatHang',
        'DaGuiNCC',
        'DangGiao',
        'DaNhapMotPhan'
    )
    GROUP BY ddh.ma_ncc, ct.ma_san_pham
),
HangDaNhap AS
(
    SELECT
        pn.ma_don_dat_hang,
        pn.ma_ncc,
        ctpn.ma_san_pham,
        SUM(ctpn.so_luong_thuc_nhan) AS tong_so_luong_nhap
    FROM PHIEU_NHAP pn
    INNER JOIN CHI_TIET_PHIEU_NHAP ctpn
        ON ctpn.ma_phieu_nhap = pn.ma_phieu_nhap
    WHERE pn.trang_thai = 'DaNhap'
    GROUP BY
        pn.ma_don_dat_hang,
        pn.ma_ncc,
        ctpn.ma_san_pham
),
HangDangVe AS
(
    SELECT
        hd.ma_ncc,
        hd.ma_san_pham,
        SUM(
            hd.tong_so_luong_dat
            - ISNULL(hn.tong_so_luong_nhap, 0)
        ) AS so_luong_dang_ve
    FROM HangDaDat hd
    LEFT JOIN
    (
        SELECT
            ma_ncc,
            ma_san_pham,
            ma_don_dat_hang,
            SUM(tong_so_luong_nhap) AS tong_so_luong_nhap
        FROM HangDaNhap
        GROUP BY ma_ncc, ma_san_pham, ma_don_dat_hang
    ) hn
        ON hn.ma_ncc = hd.ma_ncc
        AND hn.ma_san_pham = hd.ma_san_pham
    GROUP BY hd.ma_ncc, hd.ma_san_pham
)
SELECT
    sp.ma_san_pham,
    sp.sku,
    sp.ten_san_pham,
    ISNULL(tk.so_luong_ton, 0) AS so_luong_ton,
    sp.ton_kho_toi_thieu,
    ncc.ma_ncc,
    ncc.ten_ncc,
    ncc.so_dien_thoai,
    ncc.email,
    ncc.dia_chi,
    ISNULL(spn.gia_nhap_tham_khao, 0) AS gia_tham_khao,
    ISNULL(hdv.so_luong_dang_ve, 0) AS so_luong_dang_ve,
    CASE
        WHEN sp.ton_kho_toi_thieu
             - ISNULL(tk.so_luong_ton, 0)
             - ISNULL(hdv.so_luong_dang_ve, 0) > 0
        THEN sp.ton_kho_toi_thieu
             - ISNULL(tk.so_luong_ton, 0)
             - ISNULL(hdv.so_luong_dang_ve, 0)
        ELSE 0
    END AS so_luong_de_xuat
FROM SAN_PHAM sp
INNER JOIN SAN_PHAM_NCC spn
    ON spn.ma_san_pham = sp.ma_san_pham
INNER JOIN NHA_CUNG_CAP ncc
    ON ncc.ma_ncc = spn.ma_ncc
LEFT JOIN TonKho tk
    ON tk.ma_san_pham = sp.ma_san_pham
LEFT JOIN HangDangVe hdv
    ON hdv.ma_san_pham = sp.ma_san_pham
    AND hdv.ma_ncc = spn.ma_ncc
WHERE sp.trang_thai = 'DangBan'
  AND ISNULL(tk.so_luong_ton, 0)
      + ISNULL(hdv.so_luong_dang_ve, 0)
      < sp.ton_kho_toi_thieu
ORDER BY ncc.ten_ncc, sp.ten_san_pham;";


            using SqlCommand cmd = new(sql, conn);
            using SqlDataReader reader = cmd.ExecuteReader();

            dtSapHet.Rows.Clear();

            int soDong = 0;

            while (reader.Read())
            {
                DataRow row = dtSapHet.NewRow();

                row["Chon"] = false;
                row["MaSanPham"] = reader["ma_san_pham"];
                row["MaNCC"] = reader["ma_ncc"];
                row["SKU"] = reader["sku"];
                row["TenSanPham"] = reader["ten_san_pham"];
                row["SoLuongTon"] = Convert.ToDecimal(reader["so_luong_ton"]);
                row["TonKhoToiThieu"] = Convert.ToDecimal(reader["ton_kho_toi_thieu"]);
                row["TenNCC"] = reader["ten_ncc"];
                row["SoDienThoai"] = reader["so_dien_thoai"] == DBNull.Value
                    ? "" : reader["so_dien_thoai"].ToString();
                row["Email"] = reader["email"] == DBNull.Value
                    ? "" : reader["email"].ToString();
                row["DiaChi"] = reader["dia_chi"] == DBNull.Value
                    ? "" : reader["dia_chi"].ToString();
                row["GiaThamKhao"] = Convert.ToDecimal(reader["gia_tham_khao"]);
                row["SoLuongDat"] = Convert.ToDecimal(reader["so_luong_de_xuat"]);
                row["DonGiaDat"] = Convert.ToDecimal(reader["gia_tham_khao"]);

                dtSapHet.Rows.Add(row);
                soDong++;
            }

            dtSapHet.DefaultView.RowFilter = "";

            if (cboNhaCungCap.SelectedValue != null &&
                int.TryParse(cboNhaCungCap.SelectedValue.ToString(), out int maNCC))
            {
                if (maNCC > 0)
                    dtSapHet.DefaultView.RowFilter = "MaNCC = " + maNCC;
            }

            if (soDong == 0)
            {
                MessageBox.Show(
                    "Hiện không có sản phẩm nào sắp hết hàng.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show(
                    $"Đã tải {soDong} dòng sản phẩm sắp hết hàng.\n\n" +
                    "Danh sách đã sắp xếp theo nhà cung cấp.\n" +
                    "Giá nhập tham khảo không phải giá đã thỏa thuận.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể tải danh sách sản phẩm sắp hết hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // =====================================================
    // THÊM SẢN PHẨM ĐÃ CHỌN VÀO ĐƠN
    // =====================================================


    private void BtnThemVaoDon_Click(object? sender, EventArgs e)
    {
        dgvSapHet.EndEdit();

        int maNCCDuocChon = 0;
        int soDaThem = 0;
        int soBoQua = 0;

        // Kiểm tra toàn bộ sản phẩm đang được chọn trước khi thêm.
        List<DataRow> danhSachChon = new();

        foreach (DataRowView viewRow in dtSapHet.DefaultView)
        {
            DataRow row = viewRow.Row;

            if (row["Chon"] != DBNull.Value &&
                Convert.ToBoolean(row["Chon"]))
            {
                danhSachChon.Add(row);
            }
        }

        if (danhSachChon.Count == 0)
        {
            MessageBox.Show("Vui lòng chọn ít nhất một sản phẩm.");
            return;
        }

        foreach (DataRow row in danhSachChon)
        {
            int maNCC = Convert.ToInt32(row["MaNCC"]);

            if (maNCCDuocChon == 0)
                maNCCDuocChon = maNCC;
            else if (maNCCDuocChon != maNCC)
            {
                MessageBox.Show(
                    "Các sản phẩm được chọn thuộc nhiều nhà cung cấp khác nhau.\n" +
                    "Vui lòng chỉ chọn sản phẩm của cùng một nhà cung cấp.",
                    "Không thể thêm sản phẩm",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            decimal soLuong = LayDecimal(row["SoLuongDat"]);
            decimal donGia = LayDecimal(row["DonGiaDat"]);

            if (soLuong <= 0 || donGia <= 0)
            {
                MessageBox.Show(
                    $"Sản phẩm {row["TenSanPham"]} chưa có số lượng hoặc giá đã thỏa thuận hợp lệ.");
                return;
            }
        }

        // Kiểm tra nhà cung cấp với các sản phẩm đã có trong đơn.
        if (maNCCDon != 0 && maNCCDon != maNCCDuocChon)
        {
            MessageBox.Show(
                "Đơn hiện tại đã có sản phẩm của nhà cung cấp khác.\n" +
                "Mỗi đơn chỉ được thuộc về một nhà cung cấp.",
                "Không thể thêm",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return;
        }

        // Sau khi tất cả kiểm tra hợp lệ mới bắt đầu thêm.
        foreach (DataRow row in danhSachChon)
        {
            int maSP = Convert.ToInt32(row["MaSanPham"]);

            bool daCo = false;

            foreach (DataRow chiTiet in dtChiTiet.Rows)
            {
                if (Convert.ToInt32(chiTiet["MaSanPham"]) == maSP)
                {
                    daCo = true;
                    break;
                }
            }

            if (daCo)
            {
                soBoQua++;
                continue;
            }

            decimal soLuong = LayDecimal(row["SoLuongDat"]);
            decimal donGia = LayDecimal(row["DonGiaDat"]);

            dtChiTiet.Rows.Add(
                maSP,
                row["TenSanPham"].ToString(),
                soLuong,
                donGia,
                soLuong * donGia,
                "");

            soDaThem++;
        }

        if (soDaThem > 0)
            maNCCDon = maNCCDuocChon;

        CapNhatDanhSachGoiY();
        CapNhatTongTien();

        MessageBox.Show(
            $"Đã thêm {soDaThem} sản phẩm vào đơn.\n" +
            $"Bỏ qua {soBoQua} sản phẩm đã có trong đơn.",
            "Kết quả",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }


    // =====================================================
    // XÓA SẢN PHẨM KHỎI ĐƠN
    // =====================================================

    private void BtnXoaSanPham_Click(object? sender, EventArgs e)
    {
        if (dgvChiTiet.CurrentRow == null ||
            dgvChiTiet.CurrentRow.Index < 0)
        {
            MessageBox.Show("Vui lòng chọn sản phẩm cần xóa.");
            return;
        }

        int index = dgvChiTiet.CurrentRow.Index;

        if (index >= 0 && index < dtChiTiet.Rows.Count)
        {
            dtChiTiet.Rows.RemoveAt(index);

            if (dtChiTiet.Rows.Count == 0)
                maNCCDon = 0;
        }

        CapNhatDanhSachGoiY();
        CapNhatTongTien();
    }

    // =====================================================
    // TÍNH THÀNH TIỀN
    // =====================================================

    private void DgvChiTiet_CellValueChanged(
        object? sender,
        DataGridViewCellEventArgs e)
    {
        if (e.RowIndex >= 0)
            TinhThanhTien(e.RowIndex);
    }

    private void TinhThanhTien(int rowIndex)
    {
        if (rowIndex < 0 || rowIndex >= dtChiTiet.Rows.Count)
            return;

        DataRow row = dtChiTiet.Rows[rowIndex];

        decimal soLuong = LayDecimal(row["SoLuong"]);
        decimal donGia = LayDecimal(row["DonGia"]);

        row["ThanhTien"] = soLuong * donGia;

        CapNhatTongTien();
    }

    private decimal LayDecimal(object? value)
    {
        if (value == null || value == DBNull.Value)
            return 0m;

        if (decimal.TryParse(
            Convert.ToString(value),
            NumberStyles.Any,
            CultureInfo.CurrentCulture,
            out decimal result))
            return result;

        if (decimal.TryParse(
            Convert.ToString(value),
            NumberStyles.Any,
            CultureInfo.InvariantCulture,
            out result))
            return result;

        return 0m;
    }

    private void CapNhatTongTien()
    {
        decimal tong = 0m;

        foreach (DataRow row in dtChiTiet.Rows)
            tong += LayDecimal(row["ThanhTien"]);

        lblTongTien.Text = "Tổng tiền: " + tong.ToString("N0") + " VNĐ";
    }

    // =====================================================
    // LƯU ĐƠN ĐẶT HÀNG
    // =====================================================

    private void BtnLuuDon_Click(object? sender, EventArgs e)
    {
        dgvChiTiet.EndEdit();

        if (maNCCDon <= 0)
        {
            MessageBox.Show("Vui lòng chọn sản phẩm thuộc một nhà cung cấp để lập đơn.");
            return;
        }

        if (dtChiTiet.Rows.Count == 0)
        {
            MessageBox.Show("Vui lòng thêm ít nhất một sản phẩm.");
            return;
        }

        if (maDonDaLuu > 0)
        {
            MessageBox.Show("Đơn này đã được lưu trước đó.");
            return;
        }

        HashSet<int> danhSachMaSP = new();

        foreach (DataRow row in dtChiTiet.Rows)
        {
            if (row["MaSanPham"] == DBNull.Value)
            {
                MessageBox.Show("Có dòng chưa chọn sản phẩm.");
                return;
            }

            int maSP = Convert.ToInt32(row["MaSanPham"]);
            decimal soLuong = LayDecimal(row["SoLuong"]);
            decimal donGia = LayDecimal(row["DonGia"]);

            if (soLuong <= 0)
            {
                MessageBox.Show("Số lượng đặt phải lớn hơn 0.");
                return;
            }

            if (donGia <= 0)
            {
                MessageBox.Show("Đơn giá đã thỏa thuận phải lớn hơn 0.");
                return;
            }

            if (!danhSachMaSP.Add(maSP))
            {
                MessageBox.Show("Một sản phẩm xuất hiện nhiều lần trong đơn.");
                return;
            }
        }

        DateTime? ngayDuKien = dtpNgayDuKien.Checked
            ? dtpNgayDuKien.Value.Date
            : null;

        try
        {
            using SqlConnection conn = Database.GetConnection();
            conn.Open();

            using SqlTransaction tran = conn.BeginTransaction();

            try
            {
                foreach (int maSP in danhSachMaSP)
                {
                    using SqlCommand cmdKiemTra = new(
                        @"SELECT COUNT(*)
                          FROM SAN_PHAM_NCC
                          WHERE ma_san_pham = @ma_san_pham
                            AND ma_ncc = @ma_ncc",
                        conn,
                        tran);

                    cmdKiemTra.Parameters.Add("@ma_san_pham", SqlDbType.Int).Value = maSP;
                    cmdKiemTra.Parameters.Add("@ma_ncc", SqlDbType.Int).Value = maNCCDon;

                    int hopLe = Convert.ToInt32(cmdKiemTra.ExecuteScalar());

                    if (hopLe == 0)
                    {
                        throw new InvalidOperationException(
                            $"Sản phẩm mã {maSP} không thuộc nhà cung cấp đã chọn.");
                    }
                }

                int maDon;

                using (SqlCommand cmd = new(
                    @"INSERT INTO DON_DAT_HANG
                      (
                          ma_ncc,
                          ma_nhan_vien,
                          ngay_du_kien_giao,
                          trang_thai,
                          ghi_chu
                      )
                      OUTPUT INSERTED.ma_don_dat_hang
                      VALUES
                      (
                          @ma_ncc,
                          @ma_nhan_vien,
                          @ngay_du_kien_giao,
                          'DaDatHang',
                          @ghi_chu
                      )",
                    conn,
                    tran))
                {
                    cmd.Parameters.Add("@ma_ncc", SqlDbType.Int).Value = maNCCDon;
                    cmd.Parameters.Add("@ma_nhan_vien", SqlDbType.Int).Value =
                        currentUser.MaNhanVien;

                    cmd.Parameters.Add("@ngay_du_kien_giao", SqlDbType.Date).Value =
                        ngayDuKien.HasValue
                            ? ngayDuKien.Value
                            : DBNull.Value;

                    cmd.Parameters.Add("@ghi_chu", SqlDbType.NVarChar, 255).Value =
                        string.IsNullOrWhiteSpace(txtGhiChu.Text)
                            ? DBNull.Value
                            : txtGhiChu.Text.Trim();

                    maDon = Convert.ToInt32(cmd.ExecuteScalar());
                }

                foreach (DataRow row in dtChiTiet.Rows)
                {
                    using SqlCommand cmd = new(
                        @"INSERT INTO CHI_TIET_DON_DAT_HANG
                          (
                              ma_don_dat_hang,
                              ma_san_pham,
                              so_luong_dat,
                              don_gia_dat,
                              ghi_chu
                          )
                          VALUES
                          (
                              @ma_don,
                              @ma_san_pham,
                              @so_luong,
                              @don_gia,
                              @ghi_chu
                          )",
                        conn,
                        tran);

                    cmd.Parameters.Add("@ma_don", SqlDbType.Int).Value = maDon;
                    cmd.Parameters.Add("@ma_san_pham", SqlDbType.Int).Value =
                        Convert.ToInt32(row["MaSanPham"]);

                    cmd.Parameters.Add("@so_luong", SqlDbType.Decimal).Value =
                        LayDecimal(row["SoLuong"]);
                    cmd.Parameters["@so_luong"].Precision = 18;
                    cmd.Parameters["@so_luong"].Scale = 3;

                    cmd.Parameters.Add("@don_gia", SqlDbType.Decimal).Value =
                        LayDecimal(row["DonGia"]);
                    cmd.Parameters["@don_gia"].Precision = 15;
                    cmd.Parameters["@don_gia"].Scale = 2;

                    cmd.Parameters.Add("@ghi_chu", SqlDbType.NVarChar, 255).Value =
                        string.IsNullOrWhiteSpace(row["GhiChu"].ToString())
                            ? DBNull.Value
                            : row["GhiChu"].ToString()!.Trim();

                    cmd.ExecuteNonQuery();
                }

                tran.Commit();

                maDonDaLuu = maDon;

                lblTrangThai.Text =
                    $"Đơn số: {maDon} | Trạng thái: Đã đặt hàng";

                btnLuuDon.Enabled = false;

                MessageBox.Show(
                    $"Lưu đơn đặt hàng thành công!\nMã đơn: {maDon}",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch
            {
                tran.Rollback();
                throw;
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể lưu đơn đặt hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

  
}
