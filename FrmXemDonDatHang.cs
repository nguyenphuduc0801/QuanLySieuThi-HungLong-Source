
using System;
using System.Data;
using System.Drawing;
using System.Drawing.Printing;
using System.Globalization;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace QuanLySieuThi;

public class FrmXemDonDatHang : Form
{
    private readonly int maDon;
    private readonly PrintDocument printDocument = new();
    private readonly PrintPreviewDialog printPreviewDialog = new();

    private DataTable printData = new();
    private DataRow? header;

    private decimal tongTien;
    private int printRowIndex;
    private int printPageNumber;

    private static readonly CultureInfo ViCulture =
        CultureInfo.GetCultureInfo("vi-VN");

    private const string DiaChiSieuThi =
        "Số 24 phố Phú Gia, phường Phú Thượng, Thành phố Hà Nội";

    public FrmXemDonDatHang(int maDon)
    {
        this.maDon = maDon;

        Text = $"Xem trước đơn đặt hàng #{maDon}";
        StartPosition = FormStartPosition.CenterParent;
        ShowInTaskbar = false;
        FormBorderStyle = FormBorderStyle.FixedToolWindow;
        Size = new Size(1, 1);
        Opacity = 0;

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
            new Margins(40, 40, 40, 45);

        printPreviewDialog.Document = printDocument;
        printPreviewDialog.Width = 1000;
        printPreviewDialog.Height = 750;

        Shown += FrmXemDonDatHang_Shown;
    }

    private void FrmXemDonDatHang_Shown(object? sender, EventArgs e)
    {
        if (!LoadDuLieu())
        {
            Close();
            return;
        }

        try
        {
            printPreviewDialog.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể xem trước đơn đặt hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }

        Close();
    }

    private bool LoadDuLieu()
    {
        try
        {
            using SqlConnection conn = Database.GetConnection();
            conn.Open();

            string sqlHeader = @"
                SELECT
                    ddh.ma_don_dat_hang,
                    ddh.ngay_du_kien_giao,
                    ISNULL(ddh.ghi_chu, N'') AS ghi_chu,
                    ncc.ten_ncc,
                    ISNULL(ncc.ma_so_thue, N'') AS ma_so_thue,
                    ISNULL(ncc.dia_chi, N'') AS dia_chi,
                    ISNULL(ncc.so_dien_thoai, N'') AS so_dien_thoai,
                    ISNULL(ncc.email, N'') AS email
                FROM DON_DAT_HANG ddh
                INNER JOIN NHA_CUNG_CAP ncc
                    ON ddh.ma_ncc = ncc.ma_ncc
                WHERE ddh.ma_don_dat_hang = @ma_don;";

            DataTable dtHeader = new();

            using (SqlDataAdapter da = new(sqlHeader, conn))
            {
                da.SelectCommand!.Parameters.Add(
                    "@ma_don", SqlDbType.Int).Value = maDon;

                da.Fill(dtHeader);
            }

            if (dtHeader.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Không tìm thấy đơn đặt hàng.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }

            header = dtHeader.Rows[0];

            string sqlDetail = @"
                 SELECT
                  sp.sku AS [Mã hàng],
                     sp.ten_san_pham AS [Tên sản phẩm],
        sp.don_vi_tinh AS [Đơn vị tính],
        ct.so_luong_dat AS [Số lượng đặt],
        ct.don_gia_dat AS [Đơn giá],
        ct.so_luong_dat * ct.don_gia_dat AS [Thành tiền]
    FROM CHI_TIET_DON_DAT_HANG ct
    INNER JOIN SAN_PHAM sp
        ON ct.ma_san_pham = sp.ma_san_pham
    WHERE ct.ma_don_dat_hang = @ma_don
    ORDER BY sp.ten_san_pham;";

            printData = new DataTable();

            using (SqlDataAdapter da = new(sqlDetail, conn))
            {
                da.SelectCommand!.Parameters.Add(
                    "@ma_don", SqlDbType.Int).Value = maDon;

                da.Fill(printData);
            }

            if (printData.Rows.Count == 0)
            {
                MessageBox.Show(
                    "Đơn đặt hàng chưa có sản phẩm.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }

            tongTien = 0m;

            foreach (DataRow row in printData.Rows)
                tongTien += Convert.ToDecimal(row["Thành tiền"]);

            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không tải được thông tin đơn đặt hàng.\n" + ex.Message,
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return false;
        }
    }

    private static string FormatPrintValue(
        object value,
        DataColumn column)
    {
        if (value == DBNull.Value)
            return "";

        if (column.ColumnName == "Số lượng đặt")
            return Convert.ToDecimal(value).ToString("N3", ViCulture);

        if (column.ColumnName == "Đơn giá" ||
            column.ColumnName == "Thành tiền")
            return Convert.ToDecimal(value).ToString("N0", ViCulture);

        return Convert.ToString(value, ViCulture) ?? "";
    }

    private void PrintDocument_PrintPage(
        object? sender,
        PrintPageEventArgs e)
    {
        if (header == null)
            return;

        Graphics g = e.Graphics;
        g.SmoothingMode =
            System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

        Rectangle bounds = e.MarginBounds;
        float x = bounds.Left;
        float y = bounds.Top;
        float width = bounds.Width;

        using Font font = new("Times New Roman", 10);
        using Font boldFont = new("Times New Roman", 10, FontStyle.Bold);
        using Font titleFont = new("Times New Roman", 16, FontStyle.Bold);
        using Font countryFont = new("Times New Roman", 11, FontStyle.Bold);
        using Font smallFont = new("Times New Roman", 9, FontStyle.Italic);
        using Pen pen = new(Color.Black, 0.7f);
        using SolidBrush brush = new(Color.Black);
        using SolidBrush headerBrush =
            new(Color.FromArgb(232, 243, 235));

        using StringFormat center = new()
        {
            Alignment = StringAlignment.Center,
            LineAlignment = StringAlignment.Center
        };

        using StringFormat left = new()
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Center
        };

        using StringFormat right = new()
        {
            Alignment = StringAlignment.Far,
            LineAlignment = StringAlignment.Center
        };

        using StringFormat wrapLeft = new()
        {
            Alignment = StringAlignment.Near,
            LineAlignment = StringAlignment.Near,
            Trimming = StringTrimming.Word
        };

        float DrawWrapped(
            string text,
            Font selectedFont,
            float drawX,
            float drawY,
            float drawWidth)
        {
            if (string.IsNullOrWhiteSpace(text))
                return selectedFont.GetHeight(g) + 3;

            SizeF measured = g.MeasureString(
                text,
                selectedFont,
                new SizeF(drawWidth, 1000),
                wrapLeft);

            float height = Math.Max(
                selectedFont.GetHeight(g) + 3,
                measured.Height + 3);

            g.DrawString(
                text,
                selectedFont,
                brush,
                new RectangleF(drawX, drawY, drawWidth, height),
                wrapLeft);

            return height;
        }

        // PHẦN ĐẦU ĐƠN ĐẶT HÀNG
        if (printPageNumber == 0)
        {
            g.DrawString(
                "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
                countryFont, brush,
                new RectangleF(x, y, width, 20), center);
            y += 20;

            g.DrawString(
                "Độc lập - Tự do - Hạnh phúc",
                boldFont, brush,
                new RectangleF(x, y, width, 20), center);
            y += 20;

            g.DrawString(
                "-------------------------",
                font, brush,
                new RectangleF(x, y, width, 15), center);
            y += 23;

            g.DrawString(
                "ĐƠN ĐẶT HÀNG",
                titleFont, brush,
                new RectangleF(x, y, width, 28), center);
            y += 32;

            g.DrawString(
                $"Số: DDH-{maDon}",
                font, brush,
                new RectangleF(x, y, width, 20), center);
            y += 30;

            g.DrawString(
                $"Kính gửi: {header["ten_ncc"]}",
                boldFont, brush,
                new RectangleF(x, y, width, 22), left);
            y += 28;

            // THÔNG TIN BÊN MUA VÀ NHÀ CUNG CẤP
            float gap = 18;
            float infoWidth = (width - gap) / 2;
            float buyerY = y;
            float supplierY = y;
            float supplierX = x + infoWidth + gap;

            g.DrawString(
                "BÊN ĐẶT HÀNG",
                boldFont, brush,
                new RectangleF(x, buyerY, infoWidth, 20), left);
            buyerY += 22;

            foreach (string line in new[]
            {
            "Tên đơn vị: HƯNG LONG MINI MART",
            $"Địa chỉ: {DiaChiSieuThi}",
            "Điện thoại: 024 3975 7575",
            "Email: hunglongminimart@gmail.com"
            })
            {
                buyerY += DrawWrapped(
                    line, font, x, buyerY, infoWidth);
            }

            g.DrawString(
                "NHÀ CUNG CẤP",
                boldFont, brush,
                new RectangleF(supplierX, supplierY, infoWidth, 20), left);
            supplierY += 22;

            foreach (string line in new[]
            {
                $"Tên đơn vị: {header["ten_ncc"]}",
                $"Mã số thuế: {header["ma_so_thue"]}",
                $"Địa chỉ: {header["dia_chi"]}",
                $"Điện thoại: {header["so_dien_thoai"]}",
                $"Email: {header["email"]}"
            })
            {
                supplierY += DrawWrapped(
                    line, font, supplierX, supplierY, infoWidth);
            }

            y = Math.Max(buyerY, supplierY) + 12;

            string ngayGiao = header["ngay_du_kien_giao"] == DBNull.Value
                ? "Chưa xác định"
                : Convert.ToDateTime(header["ngay_du_kien_giao"])
                    .ToString("dd/MM/yyyy", ViCulture);

            g.DrawString(
                $"Ngày xuất tài liệu: {DateTime.Now:dd/MM/yyyy}",
                font, brush,
                new RectangleF(x, y, width, 20), left);
            y += 21;

            g.DrawString(
                $"Thời gian dự kiến giao hàng: {ngayGiao}",
                font, brush,
                new RectangleF(x, y, width, 20), left);
            y += 21;

            g.DrawString(
                $"Địa điểm giao hàng: {DiaChiSieuThi}",
                font, brush,
                new RectangleF(x, y, width, 20), left);
            y += 28;
        }
        else
        {
            g.DrawString(
                $"ĐƠN ĐẶT HÀNG DDH-{maDon} (tiếp theo)",
                titleFont, brush,
                new RectangleF(x, y, width, 28), center);
            y += 38;
        }

        // BẢNG SẢN PHẨM - 7 CỘT
        string[] headers =
        {
    "STT", "Mã hàng", "Tên mặt hàng", "ĐVT",
    "Số lượng", "Đơn giá", "Thành tiền"
};

        float[] weights =
        {
    0.06f, 0.14f, 0.24f, 0.08f,
    0.13f, 0.16f, 0.19f
};

        float[] columnWidths = new float[weights.Length];

        for (int i = 0; i < weights.Length; i++)
            columnWidths[i] = width * weights[i];

        const float tableHeaderHeight = 34;
        float currentX = x;

        for (int i = 0; i < headers.Length; i++)
        {
            RectangleF cell = new(
                currentX, y, columnWidths[i], tableHeaderHeight);

            g.FillRectangle(headerBrush, cell);
            g.DrawRectangle(pen, cell.X, cell.Y, cell.Width, cell.Height);
            g.DrawString(
                headers[i], boldFont, brush,
                new RectangleF(
                    cell.X + 2, cell.Y + 2,
                    cell.Width - 4, cell.Height - 4),
                center);

            currentX += columnWidths[i];
        }

        y += tableHeaderHeight;

        // CÁC DÒNG SẢN PHẨM
        while (printRowIndex < printData.Rows.Count)
        {
            DataRow row = printData.Rows[printRowIndex];

            string[] values =
 {
    (printRowIndex + 1).ToString(),
    row["Mã hàng"].ToString() ?? "",
    row["Tên sản phẩm"].ToString() ?? "",
    row["Đơn vị tính"].ToString() ?? "",
    Convert.ToDecimal(row["Số lượng đặt"]).ToString("N3", ViCulture),
    Convert.ToDecimal(row["Đơn giá"]).ToString("N0", ViCulture),
    Convert.ToDecimal(row["Thành tiền"]).ToString("N0", ViCulture)
};

            SizeF productSize = g.MeasureString(
     values[2], font,
     new SizeF(columnWidths[2] - 8, 1000),
     wrapLeft);

            float rowHeight = Math.Max(30, productSize.Height + 10);

            // Chừa chỗ cho phần tổng tiền và chữ ký ở trang cuối
            if (y + rowHeight > bounds.Bottom - 175)
                break;

            currentX = x;

            for (int i = 0; i < values.Length; i++)
            {
                RectangleF cell = new(
                    currentX, y, columnWidths[i], rowHeight);

                g.DrawRectangle(pen, cell.X, cell.Y, cell.Width, cell.Height);

                g.DrawString(
                    values[i], font, brush,
                    new RectangleF(
                        cell.X + 4, cell.Y + 3,
                        cell.Width - 8, cell.Height - 6),
                    i == 2 ? wrapLeft : center);

                currentX += columnWidths[i];
            }

            y += rowHeight;
            printRowIndex++;
        }

        bool allRowsPrinted = printRowIndex >= printData.Rows.Count;

        if (allRowsPrinted)
        {
            y += 12;

            RectangleF totalRect = new(x, y, width, 34);
            g.FillRectangle(headerBrush, totalRect);
            g.DrawRectangle(
                pen, totalRect.X, totalRect.Y,
                totalRect.Width, totalRect.Height);

            g.DrawString(
                $"TỔNG TIỀN ĐƠN HÀNG: {tongTien.ToString("N0", ViCulture)} VNĐ",
                boldFont, brush,
                new RectangleF(
                    totalRect.X + 8, totalRect.Y + 2,
                    totalRect.Width - 16, totalRect.Height - 4),
                right);

            y += 45;

            string ghiChu = header["ghi_chu"].ToString() ?? "";

            if (!string.IsNullOrWhiteSpace(ghiChu))
            {
                y += DrawWrapped(
                    $"Ghi chú: {ghiChu}", font, x, y, width);
                y += 8;
            }

            // KHU VỰC CHỮ KÝ
            float signatureWidth = width * 0.44f;
            float signatureGap = width * 0.12f;

            float leftSignatureX = x;
            float rightSignatureX = x + signatureWidth + signatureGap;

            g.DrawString(
                $"Ngày {DateTime.Now:dd/MM/yyyy}",
                font, brush,
                new RectangleF(leftSignatureX, y, signatureWidth, 20),
                center);

            g.DrawString(
                $"Ngày {DateTime.Now:dd/MM/yyyy}",
                font, brush,
                new RectangleF(rightSignatureX, y, signatureWidth, 20),
                center);

            y += 23;

            g.DrawString(
                "NGƯỜI LẬP ĐƠN",
                boldFont, brush,
                new RectangleF(leftSignatureX, y, signatureWidth, 20),
                center);

            g.DrawString(
                "QUẢN LÝ SIÊU THỊ",
                boldFont, brush,
                new RectangleF(rightSignatureX, y, signatureWidth, 20),
                center);

            y += 65;

            g.DrawString(
                "(Ký và ghi rõ họ tên)",
                smallFont, brush,
                new RectangleF(leftSignatureX, y, signatureWidth, 20),
                center);

            g.DrawString(
                "(Ký và ghi rõ họ tên)",
                smallFont, brush,
                new RectangleF(rightSignatureX, y, signatureWidth, 20),
                center);
        }
            // CHÂN TRANG
            printPageNumber++;

        g.DrawLine(
            pen,
            bounds.Left, bounds.Bottom - 22,
            bounds.Right, bounds.Bottom - 22);

        g.DrawString(
            $"HƯNG LONG MINI MART | Đơn đặt hàng DDH-{maDon}",
            smallFont, brush,
            new RectangleF(
                bounds.Left, bounds.Bottom - 19,
                width * 0.75f, 16),
            left);

        g.DrawString(
            $"Trang {printPageNumber}",
            smallFont, brush,
            new RectangleF(
                bounds.Left + width * 0.75f,
                bounds.Bottom - 19,
                width * 0.25f, 16),
            right);

        e.HasMorePages = !allRowsPrinted;
    }
}
