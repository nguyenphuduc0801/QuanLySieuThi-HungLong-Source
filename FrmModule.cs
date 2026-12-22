namespace QuanLySieuThi;
public class FrmModule : Form
{
    public FrmModule(string title)
    {
        Text = title; BackColor = AppTheme.Canvas; Font = AppTheme.Body; Padding = new Padding(0);
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, BackColor = AppTheme.Canvas, Margin = Padding.Empty, Padding = new Padding(0) };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(root);
        var intro = new Panel { Dock = DockStyle.Fill, Padding = new Padding(4, 12, 4, 4), MinimumSize = new Size(0, 48) };
        intro.Controls.Add(new Label { Text = "Quản lý " + title.ToLowerInvariant(), AutoSize = true, Font = AppTheme.SubHeading, ForeColor = AppTheme.Muted, Location = new Point(2, 12) });
        root.Controls.Add(intro, 0, 0);

        var tools = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, BackColor = Color.White, Padding = new Padding(10), WrapContents = true, FlowDirection = FlowDirection.LeftToRight };
        var search = new TextBox { Width = 220, Height = 32, Font = AppTheme.Body, PlaceholderText = "Tìm kiếm...", Margin = new Padding(4, 4, 8, 4) };
        tools.Controls.Add(search);
        tools.Controls.Add(AppTheme.MakeButton("Tìm kiếm", AppTheme.Green, Color.White, 100));
        tools.Controls.Add(AppTheme.MakeButton("Thêm mới", AppTheme.Green, Color.White, 100));
        tools.Controls.Add(AppTheme.MakeButton("Chỉnh sửa", AppTheme.Yellow, AppTheme.Ink, 100));
        tools.Controls.Add(AppTheme.MakeButton("Xóa", AppTheme.Red, Color.White, 80));
        tools.Controls.Add(AppTheme.MakeButton("Làm mới", Color.FromArgb(235, 239, 235), AppTheme.Ink, 90));
        root.Controls.Add(tools, 0, 1);

        var grid = new DataGridView { Dock = DockStyle.Fill };
        AppTheme.StyleGrid(grid);
        grid.Columns.Add("stt", "STT"); grid.Columns.Add("code", "Mã"); grid.Columns.Add("name", "Tên / Nội dung"); grid.Columns.Add("status", "Trạng thái"); grid.Columns.Add("note", "Ghi chú");
        grid.Rows.Add("1", "—", "Dữ liệu sẽ tải từ cơ sở dữ liệu", "Chưa kết nối", "Khung giao diện");
        var holder = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(10), Margin = new Padding(0, 8, 0, 0) };
        holder.Controls.Add(grid); root.Controls.Add(holder, 0, 2);
    }
}
