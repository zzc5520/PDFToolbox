using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace ExcelToPdf
{
    internal static class ModernStyle
    {
        public static readonly Color Canvas = Color.FromArgb(245, 245, 247);
        public static readonly Color Paper = Color.White;
        public static readonly Color Ink = Color.FromArgb(29, 29, 31);
        public static readonly Color Muted = Color.FromArgb(93, 96, 104);
        public static readonly Color Accent = Color.FromArgb(0, 102, 204);
        public static readonly Color BlueWash = Color.FromArgb(232, 242, 255);
        public static readonly Color Field = Color.FromArgb(242, 243, 246);
        public static readonly Color Line = Color.FromArgb(223, 225, 231);
        public static readonly Color Danger = Color.FromArgb(178, 47, 49);
        public const TextFormatFlags PreserveGraphics = TextFormatFlags.PreserveGraphicsClipping |
            TextFormatFlags.PreserveGraphicsTranslateTransform;

        public static Font Font(float size, FontStyle style = FontStyle.Regular)
        {
            return new Font("Microsoft YaHei UI", size, style);
        }

        public static GraphicsPath RoundPath(RectangleF rect, float radius)
        {
            var path = new GraphicsPath();
            if (rect.Width <= 0 || rect.Height <= 0)
                return path;
            float diameter = Math.Min(radius * 2, Math.Min(rect.Width, rect.Height));
            path.AddArc(rect.Left, rect.Top, diameter, diameter, 180, 90);
            path.AddArc(rect.Right - diameter, rect.Top, diameter, diameter, 270, 90);
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(rect.Left, rect.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static void Round(Graphics g, RectangleF rect, float radius, Color fill, Color border)
        {
            using (GraphicsPath path = RoundPath(rect, radius))
            using (var brush = new SolidBrush(fill))
            {
                g.FillPath(brush, path);
                if (border.A > 0)
                    using (var pen = new Pen(border))
                        g.DrawPath(pen, path);
            }
        }

        public static void FillBackground(PaintEventArgs e, Color color)
        {
            using (var brush = new SolidBrush(color))
                e.Graphics.FillRectangle(brush, e.ClipRectangle);
        }

        public static Label Heading(string text, float size = 13)
        {
            return new Label
            {
                Text = text, ForeColor = Ink, Font = Font(size, FontStyle.Bold), Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft, Margin = Padding.Empty, AutoEllipsis = true
            };
        }

        public static RoundedPanel Input(Control editor, bool full = false)
        {
            var host = new RoundedPanel { BackColor = Field, CornerColor = Paper, Border = Color.Transparent, Radius = 9,
                Padding = new Padding(9, 6, 8, 4), Margin = new Padding(0, 3, 5, 3), Dock = DockStyle.Fill };
            host.Controls.Add(editor);
            editor.BackColor = Field;
            editor.ForeColor = Ink;
            editor.Dock = DockStyle.Top;
            if (editor is TextBox)
                ((TextBox)editor).BorderStyle = BorderStyle.None;
            if (editor is NumericUpDown)
                ((NumericUpDown)editor).BorderStyle = BorderStyle.None;
            if (editor is ComboBox)
                ((ComboBox)editor).FlatStyle = FlatStyle.Flat;
            if (full)
                host.Margin = new Padding(0, 3, 0, 3);
            return host;
        }
    }

    internal sealed class RoundedPanel : Panel
    {
        public Color CornerColor = ModernStyle.Canvas;
        public Color Border = ModernStyle.Line;
        public float Radius = 19;

        public RoundedPanel()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.Opaque | ControlStyles.ResizeRedraw, true);
            BackColor = ModernStyle.Paper;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            ModernStyle.FillBackground(e, CornerColor);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            ModernStyle.Round(e.Graphics, new RectangleF(0.5F, 0.5F, Width - 1, Height - 1), Radius, BackColor, Border);
        }
    }

    internal enum ButtonStyle { Quiet, Primary, Tinted, Nav }

    internal sealed class ModernButton : Button
    {
        private bool hover, down;
        private bool active;
        private readonly ButtonStyle style;

        public ModernButton(string text, int width, ButtonStyle style = ButtonStyle.Quiet)
        {
            this.style = style;
            Text = text;
            Size = new Size(width, 33);
            Margin = new Padding(8, 0, 0, 0);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            UseVisualStyleBackColor = false;
            Cursor = Cursors.Hand;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.Opaque | ControlStyles.ResizeRedraw, true);
        }

        public bool Active
        {
            get { return active; }
            set { active = value; Invalidate(); }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            ModernStyle.FillBackground(e, BackColor);
            Color fill = ModernStyle.Field, text = ModernStyle.Ink;
            if (style == ButtonStyle.Primary)
            {
                fill = !Enabled ? Color.FromArgb(218, 230, 245) :
                    down ? Color.FromArgb(0, 80, 164) : hover ? Color.FromArgb(0, 91, 187) : ModernStyle.Accent;
                text = Enabled ? Color.White : Color.FromArgb(107, 130, 157);
            }
            else if ((style == ButtonStyle.Nav && Active) || style == ButtonStyle.Tinted)
            {
                fill = Enabled ? (hover ? Color.FromArgb(218, 234, 254) : ModernStyle.BlueWash) : ModernStyle.Field;
                text = Enabled ? ModernStyle.Accent : Color.FromArgb(136, 139, 146);
            }
            else
            {
                fill = Enabled && hover ? Color.FromArgb(232, 233, 238) :
                    style == ButtonStyle.Nav ? BackColor : ModernStyle.Field;
                if (!Enabled) text = Color.FromArgb(135, 139, 147);
            }

            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            var bounds = new RectangleF(1.5F, 1.5F, Width - 3, Height - 3);
            ModernStyle.Round(e.Graphics, bounds, Height / 2F, fill,
                Focused && ShowFocusCues ? ModernStyle.Accent : Color.Transparent);
            TextRenderer.DrawText(e.Graphics, Text, Font, ClientRectangle, text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.EndEllipsis | ModernStyle.PreserveGraphics);
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); hover = true; Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); hover = down = false; Invalidate(); }
        protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); down = true; Invalidate(); }
        protected override void OnMouseUp(MouseEventArgs e) { base.OnMouseUp(e); down = false; Invalidate(); }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }
        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }
    }

    internal sealed class ModernCheck : CheckBox
    {
        public ModernCheck(string text)
        {
            Text = text;
            AutoSize = true;
            Cursor = Cursors.Hand;
            UseVisualStyleBackColor = false;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.Opaque | ControlStyles.ResizeRedraw, true);
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size measured = TextRenderer.MeasureText(Text, Font);
            return new Size(measured.Width + 45, Math.Max(25, measured.Height + 4));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            ModernStyle.FillBackground(e, BackColor);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            float y = (Height - 18F) / 2;
            Color rail = Enabled ? (Checked ? ModernStyle.Accent : Color.FromArgb(207, 210, 219)) :
                Color.FromArgb(227, 229, 234);
            ModernStyle.Round(e.Graphics, new RectangleF(1, y, 34, 18), 9, rail,
                Focused && ShowFocusCues ? ModernStyle.Accent : Color.Transparent);
            e.Graphics.FillEllipse(Brushes.White, Checked ? 19F : 3F, y + 2, 14, 14);
            TextRenderer.DrawText(e.Graphics, Text, Font, new Rectangle(43, 0, Math.Max(0, Width - 43), Height),
                Enabled ? ModernStyle.Ink : ModernStyle.Muted,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.EndEllipsis | ModernStyle.PreserveGraphics);
        }

        protected override void OnCheckedChanged(EventArgs e) { base.OnCheckedChanged(e); Invalidate(); }
    }

    internal sealed class DropSurface : Label
    {
        private readonly Font title = ModernStyle.Font(15, FontStyle.Bold);
        private bool highlight;

        public DropSurface()
        {
            Dock = DockStyle.Fill;
            Margin = new Padding(0, 3, 0, 0);
            Cursor = Cursors.Hand;
            AccessibleName = "选择或拖放文件";
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.Opaque | ControlStyles.ResizeRedraw, true);
        }

        public bool Highlight
        {
            get { return highlight; }
            set { highlight = value; Invalidate(); }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            ModernStyle.FillBackground(e, BackColor);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF frame = new RectangleF(0.5F, 0.5F, Width - 1, Height - 1);
            using (GraphicsPath path = ModernStyle.RoundPath(frame, 15))
            using (var fill = new SolidBrush(Highlight ? ModernStyle.BlueWash : Color.FromArgb(249, 250, 252)))
            using (var border = new Pen(Highlight ? ModernStyle.Accent : Color.FromArgb(207, 214, 226)) { DashStyle = DashStyle.Dash })
            {
                g.FillPath(fill, path);
                g.DrawPath(border, path);
            }
            int middle = Width / 2;
            int top = Math.Max(8, (Height - 122) / 2);
            if (Height >= 105)
            {
                ModernStyle.Round(g, new RectangleF(middle - 25, top, 50, 50), 14, ModernStyle.BlueWash, Color.Transparent);
                using (var pen = new Pen(ModernStyle.Accent, 1.7F) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                {
                    g.DrawLines(pen, new[] { new Point(middle - 10, top + 20), new Point(middle - 10, top + 35),
                        new Point(middle + 10, top + 35), new Point(middle + 10, top + 20) });
                    g.DrawLine(pen, middle, top + 14, middle, top + 27);
                    g.DrawLines(pen, new[] { new Point(middle - 5, top + 22), new Point(middle, top + 27), new Point(middle + 5, top + 22) });
                }
                top += 59;
            }
            TextRenderer.DrawText(g, Highlight ? "松开以添加文件" : "拖放文件到这里", title,
                new Rectangle(10, top, Width - 20, 28), ModernStyle.Ink,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                ModernStyle.PreserveGraphics);
            TextRenderer.DrawText(g, Text, Font, new Rectangle(12, top + 32, Width - 24, 36),
                ModernStyle.Muted, TextFormatFlags.HorizontalCenter | TextFormatFlags.WordBreak | ModernStyle.PreserveGraphics);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) title.Dispose();
            base.Dispose(disposing);
        }
    }
}
