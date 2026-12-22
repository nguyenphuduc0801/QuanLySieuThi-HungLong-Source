using System.Drawing;
namespace QuanLySieuThi;
internal static class AppTheme
{
    public static readonly Color Green = Color.FromArgb(23, 107, 53);
    public static readonly Color GreenDark = Color.FromArgb(17, 78, 39);
    public static readonly Color GreenLight = Color.FromArgb(232, 243, 235);
    public static readonly Color Yellow = Color.FromArgb(242, 201, 76);
    public static readonly Color Red = Color.FromArgb(198, 40, 40);
    public static readonly Color Ink = Color.FromArgb(42, 52, 45);
    public static readonly Color Muted = Color.FromArgb(105, 116, 108);
    public static readonly Color Canvas = Color.FromArgb(246, 248, 246);
    public static readonly Color Border = Color.FromArgb(224, 231, 225);
    public static readonly Font Body = new("Segoe UI", 9.5F);
    public static readonly Font Small = new("Segoe UI", 9F);
    public static readonly Font Heading = new("Segoe UI Semibold", 17F);
    public static readonly Font SubHeading = new("Segoe UI Semibold", 10F);
    public static Button MakeButton(string text, Color back, Color fore, int width = 108)
    {
        var b = new Button { Text=text, Width=width, Height=36, FlatStyle=FlatStyle.Flat,
            BackColor=back, ForeColor=fore, Font=SubHeading, Cursor=Cursors.Hand,
            Margin=new Padding(4,0,4,0), UseVisualStyleBackColor=false };
        b.FlatAppearance.BorderSize=0;
        b.FlatAppearance.MouseOverBackColor=ControlPaint.Light(back, .12f);
        b.FlatAppearance.MouseDownBackColor=ControlPaint.Dark(back, .08f);
        return b;
    }
    public static void StyleGrid(DataGridView grid)
    {
        grid.BackgroundColor=Color.White; grid.BorderStyle=BorderStyle.None;
        grid.EnableHeadersVisualStyles=false; grid.ColumnHeadersBorderStyle=DataGridViewHeaderBorderStyle.None;
        grid.ColumnHeadersDefaultCellStyle.BackColor=GreenLight;
        grid.ColumnHeadersDefaultCellStyle.ForeColor=GreenDark;
        grid.ColumnHeadersDefaultCellStyle.Font=SubHeading;
        grid.ColumnHeadersHeight=42; grid.RowTemplate.Height=36;
        grid.DefaultCellStyle.Font=Body; grid.DefaultCellStyle.ForeColor=Ink;
        grid.DefaultCellStyle.SelectionBackColor=Color.FromArgb(218,235,222);
        grid.DefaultCellStyle.SelectionForeColor=Ink;
        grid.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(250,252,250);
        grid.GridColor=Border; grid.RowHeadersVisible=false;
        grid.SelectionMode=DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect=false; grid.AllowUserToAddRows=false;
        grid.AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill;
    }
}
