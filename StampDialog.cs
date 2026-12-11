using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace ExcelToPdf
{
    internal sealed class StampDialog : Form
    {
        private static readonly Color Muted = ModernStyle.Muted;
        private readonly string[] files;
        private readonly bool previewPdf;
        private readonly StampSettings draft;
        private readonly Label selectedImage = new Label { AutoEllipsis = true, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
        private readonly Label xLabel = new Label();
        private readonly Label yLabel = new Label();
        private readonly Label previewTitle = new Label { AutoSize = true };
        private readonly Label previewMessage = new Label { AutoEllipsis = true, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
        private readonly ComboBox file = Choice("预览文件");
        private readonly TextBox targets = new TextBox { Dock = DockStyle.Fill, AccessibleName = "当前文件盖章范围" };
        private readonly TextBox cell = new TextBox { Dock = DockStyle.Fill, AccessibleName = "Excel 默认定位单元格" };
        private readonly TextBox excelRange = new TextBox { Width = 93, AccessibleName = "Excel 预览范围" };
        private readonly ComboBox pageAnchor = Choice("默认页面定位");
        private readonly ComboBox zoom = Choice("预览缩放");
        private readonly NumericUpDown width = Measure(1, 300);
        private readonly NumericUpDown height = Measure(1, 300);
        private readonly NumericUpDown x = Measure(0, 10000);
        private readonly NumericUpDown y = Measure(0, 10000);
        private readonly NumericUpDown page = new NumericUpDown { Minimum = 1, Maximum = 1, Width = 49, AccessibleName = "预览页或工作表" };
        private readonly CheckBox ratio = new ModernCheck("保持图片比例");
        private readonly Button accept = new ModernButton("保存设置", 112, ButtonStyle.Primary);
        private readonly Button resetPosition = new ModernButton("恢复默认位置", 121);
        private readonly Button refresh = new ModernButton("按范围预览", 96);
        private readonly Panel viewport = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = ModernStyle.Field };
        private Control rangeWell;
        private readonly Panel canvas = new PreviewCanvas();
        private readonly Dictionary<string, int> availableTargets = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private StampPreview frame;
        private Bitmap stampImage;
        private bool updating, loading, dragging;
        private volatile bool closed;
        private PointF dragOffset;
        private string previewError;
        private string previewCell;
        public StampSettings Result { get; private set; }

        private string Source { get { return file.SelectedIndex < 0 ? null : files[file.SelectedIndex]; } }
        private bool IsExcel { get { return !previewPdf && Source != null && ExcelPdf.Supports(Source); } }
        private int Number { get { return frame == null ? (int)page.Value : frame.Index; } }

        public StampDialog(StampSettings previous, string[] files, string selected, bool previewPdf)
        {
            this.files = files;
            this.previewPdf = previewPdf;
            draft = previous == null ? new StampSettings() : previous.Copy();
            SuspendLayout();
            Text = previewPdf ? "公章设置 · PDF 预览" : "公章设置与预览";
            Font = ModernStyle.Font(10);
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            BackColor = ModernStyle.Canvas;
            ForeColor = ModernStyle.Ink;
            ClientSize = new Size(1090, 690);
            MinimumSize = new Size(895, 620);
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;
            ShowInTaskbar = false;

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(22, 14, 22, 11), ColumnCount = 1, RowCount = 3 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 77));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 53));
            Controls.Add(layout);

            var heading = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = Padding.Empty };
            heading.RowStyles.Add(new RowStyle(SizeType.Absolute, 47));
            heading.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            heading.Controls.Add(ModernStyle.Heading("公章设置", 24), 0, 0);
            heading.Controls.Add(new Label
            {
                Text = "选择印章后，在预览中点击或拖动定位", ForeColor = Muted, Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft, Margin = Padding.Empty
            }, 0, 1);
            layout.Controls.Add(heading, 0, 0);

            var content = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty };
            content.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 305));
            content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.Controls.Add(content, 0, 1);
            var choose = new ModernButton("选择印章图片", 152, ButtonStyle.Tinted) { Dock = DockStyle.Fill, Margin = Padding.Empty };
            content.Controls.Add(CreateInspector(choose), 0, 0);
            content.Controls.Add(CreatePreviewPanel(), 1, 0);

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Right, AutoSize = true, Padding = new Padding(0, 10, 0, 0), Margin = Padding.Empty
            };
            var cancel = new ModernButton("取消", 79) { DialogResult = DialogResult.Cancel };
            cancel.Height = accept.Height = 37;
            buttons.Controls.AddRange(new Control[] { cancel, accept });
            layout.Controls.Add(buttons, 0, 2);
            AcceptButton = accept;
            CancelButton = cancel;

            file.Items.AddRange(files.Select(Path.GetFileName).Cast<object>().ToArray());
            if (files.Length > 0)
                file.SelectedIndex = Math.Max(0, Array.IndexOf(files, selected));
            zoom.SelectedIndex = 0;
            targets.Text = draft.TargetsFor(Source);
            cell.Text = draft.Cell;
            width.Value = (decimal)draft.Width;
            height.Value = (decimal)draft.Height;
            x.Value = (decimal)draft.X;
            y.Value = (decimal)draft.Y;
            ratio.Checked = draft.KeepRatio;
            pageAnchor.SelectedIndex = (int)draft.Anchor;
            LoadImage(draft.ImagePath, false);
            height.Enabled = !ratio.Checked;

            choose.Click += delegate { PickImage(); };
            accept.Click += delegate { SaveSettings(); };
            resetPosition.Click += delegate { draft.ResetPosition(Source, Number); RefreshPreview(); };
            file.SelectedIndexChanged += delegate { SwitchFile(); };
            page.ValueChanged += delegate { if (!updating) RequestPreview((int)page.Value); };
            refresh.Click += delegate { RequestPreview(Number); };
            targets.TextChanged += delegate { if (!updating) draft.SetTargets(Source, targets.Text.Trim()); RefreshPreview(); };
            zoom.SelectedIndexChanged += delegate { ResizeCanvas(); };
            viewport.Resize += delegate { ResizeCanvas(); };
            canvas.Paint += delegate(object s, PaintEventArgs e) { PaintPreview(e.Graphics); };
            canvas.MouseDown += delegate(object s, MouseEventArgs e) { BeginDrag(e); };
            canvas.MouseMove += delegate(object s, MouseEventArgs e) { if (dragging) MoveStamp(e.Location); };
            canvas.MouseUp += delegate { EndDrag(); };
            canvas.MouseCaptureChanged += delegate { if (!canvas.Capture) EndDrag(); };
            foreach (NumericUpDown measure in new[] { height, x, y })
                measure.ValueChanged += delegate { RefreshPreview(); };
            width.ValueChanged += delegate { AdjustHeight(); RefreshPreview(); };
            ratio.CheckedChanged += delegate { height.Enabled = !ratio.Checked; AdjustHeight(); RefreshPreview(); };
            pageAnchor.SelectedIndexChanged += delegate { RefreshPreview(); };
            cell.Validated += delegate
            {
                if (IsExcel && !loading && frame != null && previewCell != CellAddress())
                    RequestPreview(Number);
            };
            Shown += delegate { RequestPreview(FirstTarget()); };
            RefreshPreview();
            ResumeLayout(true);
        }

        private Control CreateInspector(Button choose)
        {
            var card = new RoundedPanel
            {
                Dock = DockStyle.Fill, Padding = new Padding(16, 11, 16, 12), Margin = new Padding(0, 0, 13, 0)
            };
            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = ModernStyle.Paper };
            var fields = new TableLayoutPanel
            {
                Dock = DockStyle.Top, ColumnCount = 2, RowCount = 12, Margin = Padding.Empty,
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink
            };
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 116));
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            foreach (int value in new[] { 31, 37, 26, 37, 28, 37, 37, 35, 36, 14, 36 })
                fields.RowStyles.Add(new RowStyle(SizeType.Absolute, value));
            var preciseHeight = new RowStyle(SizeType.Absolute, 0);
            fields.RowStyles.Add(preciseHeight);

            fields.Controls.Add(ModernStyle.Heading("印章", 15), 0, 0);
            fields.Controls.Add(choose, 0, 1);
            fields.SetColumnSpan(choose, 2);
            selectedImage.ForeColor = Muted;
            fields.Controls.Add(selectedImage, 0, 2);
            fields.SetColumnSpan(selectedImage, 2);
            AddField(fields, 3, previewPdf ? "盖章页码" : "盖章页或工作表", targets);
            AddNote(fields, 4, "例如 1,3-5 或“全部”。");
            AddField(fields, 5, "宽度（毫米）", width);
            AddField(fields, 6, "高度（毫米）", height);
            fields.Controls.Add(ratio, 0, 7);
            fields.SetColumnSpan(ratio, 2);
            resetPosition.Dock = DockStyle.Fill;
            resetPosition.Margin = new Padding(0, 2, 0, 2);
            fields.Controls.Add(resetPosition, 0, 8);
            fields.SetColumnSpan(resetPosition, 2);
            var divider = new Panel { Dock = DockStyle.Top, Height = 1, BackColor = ModernStyle.Line, Margin = new Padding(0, 7, 0, 0) };
            fields.Controls.Add(divider, 0, 9);
            fields.SetColumnSpan(divider, 2);

            var advanced = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = previewPdf ? 4 : 5, Margin = Padding.Empty };
            advanced.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 116));
            advanced.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < advanced.RowCount; i++)
                advanced.RowStyles.Add(new RowStyle(SizeType.Absolute, i == 0 ? 29 : 37));
            AddNote(advanced, 0, "未拖动的页或表使用默认位置。");
            pageAnchor.Items.AddRange(new object[] { "左上角", "右上角", "左下角", "右下角" });
            AddField(advanced, 1, "默认页面定位", pageAnchor);
            AddField(advanced, 2, xLabel, x);
            AddField(advanced, 3, yLabel, y);
            if (!previewPdf)
                AddField(advanced, 4, "Excel 默认单元格", cell);
            advanced.Visible = false;
            fields.Controls.Add(advanced, 0, 11);
            fields.SetColumnSpan(advanced, 2);

            var precise = new ModernButton("显示精确定位", 121) { Dock = DockStyle.Fill, Margin = Padding.Empty };
            precise.Click += delegate
            {
                bool expand = preciseHeight.Height == 0;
                preciseHeight.Height = expand ? (previewPdf ? 144 : 181) : 0;
                advanced.Visible = expand;
                precise.Text = expand ? "收起精确定位" : "显示精确定位";
                if (expand)
                    scroll.ScrollControlIntoView(advanced);
            };
            fields.Controls.Add(precise, 0, 10);
            fields.SetColumnSpan(precise, 2);
            scroll.Controls.Add(fields);
            card.Controls.Add(scroll);
            return card;
        }

        private Control CreatePreviewPanel()
        {
            var card = new RoundedPanel { Dock = DockStyle.Fill, Padding = new Padding(16, 10, 16, 8), Margin = Padding.Empty };
            var preview = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Margin = Padding.Empty };
            preview.RowStyles.Add(new RowStyle(SizeType.Absolute, 33));
            preview.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            preview.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            preview.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            preview.RowStyles.Add(new RowStyle(SizeType.Absolute, 31));
            preview.Controls.Add(ModernStyle.Heading(previewPdf ? "PDF 预览" : "文档预览", 15), 0, 0);
            preview.Controls.Add(ModernStyle.Input(file, true), 0, 1);

            var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty, Padding = new Padding(0, 2, 0, 0) };
            previewTitle.Margin = new Padding(0, 8, 6, 0);
            zoom.Items.AddRange(new object[] { "适合窗口", "放大 150%", "放大 200%" });
            rangeWell = CompactInput(excelRange, 97);
            refresh.Margin = new Padding(1, 3, 0, 0);
            bar.Controls.AddRange(new[] { previewTitle, CompactInput(page, 66), CompactInput(zoom, 115), rangeWell, refresh });
            preview.Controls.Add(bar, 0, 2);
            viewport.Margin = Padding.Empty;
            viewport.Controls.Add(canvas);
            preview.Controls.Add(viewport, 0, 3);
            previewMessage.ForeColor = Muted;
            previewMessage.Margin = Padding.Empty;
            preview.Controls.Add(previewMessage, 0, 4);
            card.Controls.Add(preview);
            return card;
        }

        private static Control CompactInput(Control input, int width)
        {
            var holder = ModernStyle.Input(input);
            holder.Dock = DockStyle.None;
            holder.Size = new Size(width, 32);
            return holder;
        }

        private static ComboBox Choice(string name)
        {
            return new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = name };
        }

        private static NumericUpDown Measure(int low, int high)
        {
            return new NumericUpDown { DecimalPlaces = 2, Increment = 0.50M, Minimum = low, Maximum = high, Dock = DockStyle.Fill };
        }

        private static void AddField(TableLayoutPanel panel, int row, string name, Control input)
        {
            AddField(panel, row, new Label { Text = name }, input);
            if (String.IsNullOrEmpty(input.AccessibleName))
                input.AccessibleName = name;
        }

        private static void AddField(TableLayoutPanel panel, int row, Label label, Control input)
        {
            label.Dock = DockStyle.Fill;
            label.TextAlign = ContentAlignment.MiddleLeft;
            panel.Controls.Add(label, 0, row);
            panel.Controls.Add(ModernStyle.Input(input, true), 1, row);
        }

        private static void AddNote(TableLayoutPanel panel, int row, string text)
        {
            var label = new Label { Text = text, ForeColor = Muted, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            panel.Controls.Add(label, 0, row);
            panel.SetColumnSpan(label, 2);
        }

        private void PickImage()
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "选择印章图片",
                Filter = "印章图片 (*.png;*.jpg;*.jpeg)|*.png;*.jpg;*.jpeg",
                CheckFileExists = true
            })
                if (dialog.ShowDialog(this) == DialogResult.OK)
                    LoadImage(dialog.FileName, true);
        }

        private void LoadImage(string path, bool report)
        {
            if (path != null)
            {
                try
                {
                    Bitmap bitmap = StampImage.Load(path, 1, true);
                    if (stampImage != null) stampImage.Dispose();
                    stampImage = bitmap;
                    draft.ImagePath = path;
                    AdjustHeight();
                }
                catch (Exception error)
                {
                    if (report)
                        MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            selectedImage.Text = draft.ImagePath == null ? "PNG 或 JPG" : Path.GetFileName(draft.ImagePath);
            RefreshPreview();
        }

        private void AdjustHeight()
        {
            if (ratio.Checked && stampImage != null)
            {
                decimal value = Decimal.Round(width.Value * stampImage.Height / stampImage.Width, 2);
                height.Value = Math.Max(height.Minimum, Math.Min(height.Maximum, value));
            }
        }

        private string CellAddress()
        {
            return String.IsNullOrWhiteSpace(cell.Text) ? "A1" : cell.Text.Trim().ToUpperInvariant();
        }

        private void ReadMeasures()
        {
            draft.Cell = CellAddress();
            draft.Anchor = (PageAnchor)pageAnchor.SelectedIndex;
            draft.Width = (double)width.Value;
            draft.Height = (double)height.Value;
            draft.X = (double)x.Value;
            draft.Y = (double)y.Value;
            draft.KeepRatio = ratio.Checked;
        }

        private void SaveSettings()
        {
            ReadMeasures();
            try
            {
                if (stampImage == null)
                    throw new ArgumentException("请先选择印章图片。");
                foreach (string path in files.Length == 0 ? new string[] { null } : files)
                {
                    string value = draft.TargetsFor(path);
                    if (String.IsNullOrWhiteSpace(value))
                        throw new ArgumentException("请输入盖章页、工作表序号或“全部”。");
                    int count;
                    try
                    {
                        PageSelection.Parse(value, path != null && availableTargets.TryGetValue(path, out count) ?
                            count : Int32.MaxValue, "页面或工作表", true);
                    }
                    catch (ArgumentException error)
                    {
                        throw new ArgumentException(path == null ? error.Message : Path.GetFileName(path) + "\n" + error.Message);
                    }
                }
                if (!StampSettings.ValidCell(draft.Cell))
                    throw new ArgumentException("请输入单个 Excel 单元格，例如 A1 或 F18。");
                if (ratio.Checked && Math.Abs(draft.Height - draft.Width * stampImage.Height / stampImage.Width) > 0.011)
                    throw new ArgumentException("按图片比例计算的高度超出范围。请调整印章宽度。");
            }
            catch (ArgumentException error)
            {
                MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Result = draft;
            DialogResult = DialogResult.OK;
        }

        private int FirstTarget()
        {
            if (String.IsNullOrWhiteSpace(targets.Text))
                return 1;
            try { return PageSelection.Parse(targets.Text, Int32.MaxValue, "页面或工作表", true)[0].Item1; }
            catch (ArgumentException) { return 1; }
        }

        private void SwitchFile()
        {
            EndDrag();
            updating = true;
            targets.Text = draft.TargetsFor(Source);
            excelRange.Clear();
            updating = false;
            RequestPreview(FirstTarget());
        }

        private void RequestPreview(int requested)
        {
            if (loading || Source == null)
                return;
            ReadMeasures();
            string source = Source, range = excelRange.Text, origin = draft.Cell;
            loading = true;
            previewError = null;
            if (frame != null) frame.Dispose();
            frame = null;
            RefreshPreview();
            var worker = new Thread(delegate()
            {
                StampPreview rendered = null;
                string error = null;
                try { rendered = StampPreview.Load(source, requested, range, origin, previewPdf); }
                catch (Exception problem) { error = problem.Message; }
                try
                {
                    if (!closed)
                        Invoke((Action)delegate
                        {
                            if (closed) return;
                            frame = rendered;
                            rendered = null;
                            previewError = error;
                            updating = true;
                            page.Value = 1;
                            page.Maximum = frame == null ? 1 : frame.Count;
                            if (frame != null)
                            {
                                page.Value = frame.Index;
                                availableTargets[source] = frame.Count;
                                previewCell = origin;
                            }
                            updating = false;
                            loading = false;
                            ResizeCanvas();
                            RefreshPreview();
                        });
                }
                catch (InvalidOperationException) { }
                finally { if (rendered != null) rendered.Dispose(); }
            });
            worker.IsBackground = true;
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }

        private void ResizeCanvas()
        {
            var factors = new[] { 1.0, 1.5, 2.0 };
            double multiplier = factors[Math.Max(0, zoom.SelectedIndex)];
            viewport.AutoScrollPosition = Point.Empty;
            canvas.Size = new Size(Math.Max(1, (int)(viewport.ClientSize.Width * multiplier)),
                Math.Max(1, (int)(viewport.ClientSize.Height * multiplier)));
            canvas.Invalidate();
        }

        private RectangleF PageBounds()
        {
            if (frame == null)
                return RectangleF.Empty;
            float scale = Math.Min((canvas.ClientSize.Width - 24) / frame.Size.Width, (canvas.ClientSize.Height - 24) / frame.Size.Height);
            return scale <= 0 ? RectangleF.Empty : new RectangleF((canvas.ClientSize.Width - frame.Size.Width * scale) / 2,
                (canvas.ClientSize.Height - frame.Size.Height * scale) / 2, scale * frame.Size.Width, scale * frame.Size.Height);
        }

        private RectangleF StampBounds()
        {
            if (frame.Sheet == null)
                return draft.OnPage(frame.Size.Width, frame.Size.Height, Number, Source);
            PointF position;
            if (!draft.TryPosition(Source, Number, out position))
                position = new PointF(frame.ExcelOrigin.X + (float)StampSettings.InPoints(draft.X),
                    frame.ExcelOrigin.Y + (float)StampSettings.InPoints(draft.Y));
            return frame.Sheet.ToPage(new RectangleF(position.X, position.Y,
                (float)StampSettings.InPoints(draft.Width), (float)StampSettings.InPoints(draft.Height)));
        }

        private bool Targeted()
        {
            try
            {
                return !String.IsNullOrWhiteSpace(targets.Text) &&
                    PageSelection.Parse(targets.Text, Int32.MaxValue, "页面或工作表", true)
                        .Any(range => Number >= range.Item1 && Number <= range.Item2);
            }
            catch (ArgumentException) { return false; }
        }

        private void PaintPreview(Graphics graphics)
        {
            RectangleF area = PageBounds();
            if (area.IsEmpty)
                return;
            graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            using (var shadow = new SolidBrush(Color.FromArgb(28, 29, 29, 31)))
                graphics.FillRectangle(shadow, area.X + 2, area.Y + 3, area.Width, area.Height);
            graphics.DrawImage(frame.Image, area);
            if (stampImage == null || frame.PlacementError != null || !Targeted())
                return;
            try
            {
                RectangleF stamp = StampBounds();
                float scale = area.Width / frame.Size.Width;
                var bounds = new RectangleF(area.X + stamp.X * scale, area.Y + stamp.Y * scale, stamp.Width * scale, stamp.Height * scale);
                graphics.SetClip(area);
                graphics.DrawImage(stampImage, bounds);
                using (var pen = new Pen(ModernStyle.Accent) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dash })
                    graphics.DrawRectangle(pen, bounds.X, bounds.Y, bounds.Width, bounds.Height);
                graphics.ResetClip();
            }
            catch (InvalidOperationException) { }
        }

        private PointF PagePoint(Point point)
        {
            RectangleF area = PageBounds();
            return new PointF((point.X - area.Left) * frame.Size.Width / area.Width,
                (point.Y - area.Top) * frame.Size.Height / area.Height);
        }

        private RectangleF AllowedBounds()
        {
            var sheet = frame.Sheet;
            return sheet == null ? new RectangleF(PointF.Empty, frame.Size) : sheet.ToPage(sheet.WorksheetBounds);
        }

        private SizeF StampSizeOnPage()
        {
            var box = new RectangleF(0, 0, (float)StampSettings.InPoints(draft.Width),
                (float)StampSettings.InPoints(draft.Height));
            return frame.Sheet == null ? box.Size : frame.Sheet.ToPage(box).Size;
        }

        private void BeginDrag(MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left || frame == null || frame.PlacementError != null ||
                stampImage == null || !PageBounds().Contains(e.Location))
                return;
            PointF point = PagePoint(e.Location);
            RectangleF limits = AllowedBounds();
            if (!limits.Contains(point))
                return;
            SizeF size = StampSizeOnPage();
            if (size.Width > limits.Width || size.Height > limits.Height)
            {
                previewMessage.Text = "印章大于预览范围，请缩小印章或扩大 Excel 预览范围。";
                return;
            }
            dragOffset = new PointF(size.Width / 2, size.Height / 2);
            if (Targeted())
            {
                try
                {
                    RectangleF stamp = StampBounds();
                    if (stamp.Contains(point))
                        dragOffset = new PointF(point.X - stamp.X, point.Y - stamp.Y);
                }
                catch (InvalidOperationException) { }
            }
            else
            {
                string range = targets.Text.Trim();
                if (!String.IsNullOrWhiteSpace(range))
                {
                    try { PageSelection.Parse(range, Int32.MaxValue, "页面或工作表", true); }
                    catch (ArgumentException error) { previewMessage.Text = error.Message; return; }
                }
                targets.Text = range.Length == 0 ? Number.ToString() : range + "," + Number;
            }
            dragging = true;
            canvas.Capture = true;
            canvas.Cursor = Cursors.SizeAll;
            MoveStamp(e.Location);
        }

        private void MoveStamp(Point location)
        {
            var point = PagePoint(location);
            RectangleF limits = AllowedBounds();
            SizeF size = StampSizeOnPage();
            var topLeft = new PointF(Math.Max(limits.Left, Math.Min(limits.Right - size.Width, point.X - dragOffset.X)),
                Math.Max(limits.Top, Math.Min(limits.Bottom - size.Height, point.Y - dragOffset.Y)));
            draft.SetPosition(Source, Number, frame.Sheet == null ? topLeft : frame.Sheet.ToSheet(topLeft));
            RefreshPreview();
        }

        private void EndDrag()
        {
            if (!dragging)
                return;
            dragging = false;
            canvas.Capture = false;
            canvas.Cursor = Cursors.Cross;
            RefreshPreview();
        }

        private void RefreshPreview()
        {
            if (pageAnchor.SelectedIndex < 0)
                return;
            ReadMeasures();
            xLabel.Text = IsExcel ? "向右（毫米）" : (draft.Anchor == PageAnchor.TopRight || draft.Anchor == PageAnchor.BottomRight ? "距右（毫米）" : "距左（毫米）");
            yLabel.Text = IsExcel ? "向下（毫米）" : (draft.Anchor == PageAnchor.BottomLeft || draft.Anchor == PageAnchor.BottomRight ? "距下（毫米）" : "距上（毫米）");
            file.Enabled = files.Length > 0 && !loading;
            page.Enabled = frame != null && !loading;
            pageAnchor.Enabled = !IsExcel;
            cell.Enabled = IsExcel || Source == null;
            rangeWell.Visible = refresh.Visible = IsExcel;
            refresh.Enabled = !loading;
            PointF position;
            bool customized = draft.TryPosition(Source, Number, out position);
            resetPosition.Enabled = frame != null && customized;
            previewTitle.Text = frame == null ? (IsExcel ? "工作表" : "预览页") : (IsExcel ? "工作表 / " + frame.Count : "页码 / " + frame.Count);
            if (loading)
                previewMessage.Text = "正在加载文档预览…";
            else if (previewError != null)
                previewMessage.Text = previewError;
            else if (frame == null)
                previewMessage.Text = "添加 Word、Excel 或 PDF 后，可在这里拖动印章。";
            else if (frame.PlacementError != null)
                previewMessage.Text = frame.PlacementError;
            else
            {
                string detail = IsExcel ? frame.Name + " · " : "";
                previewMessage.Text = detail + (stampImage == null ? "请先选择印章图片" :
                    customized ? "已定位本页或表，可继续拖动" :
                    Targeted() ? "拖动印章，或点击页面放置" : "本页或表未选，点击预览即可加入并定位");
                if (stampImage != null && Targeted())
                {
                    try
                    {
                        if (!AllowedBounds().IntersectsWith(StampBounds()))
                            previewMessage.Text = "当前位置在预览范围外，可点击预览重新定位。";
                    }
                    catch (InvalidOperationException) { previewMessage.Text = "当前尺寸或位置超出页面，可调整尺寸后重新放置。"; }
                }
            }
            canvas.Cursor = dragging ? Cursors.SizeAll :
                frame != null && frame.PlacementError == null && stampImage != null ? Cursors.Cross : Cursors.Default;
            canvas.Invalidate();
        }

        protected override void Dispose(bool disposing)
        {
            closed = true;
            if (disposing)
            {
                if (stampImage != null) stampImage.Dispose();
                if (frame != null) frame.Dispose();
            }
            base.Dispose(disposing);
        }

        private sealed class PreviewCanvas : Panel
        {
            public PreviewCanvas() { DoubleBuffered = true; }
        }
    }
}
