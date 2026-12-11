using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("PDF 工具箱")]
[assembly: System.Reflection.AssemblyDescription("本地文档转换、PDF 拆分与合并")]
[assembly: System.Reflection.AssemblyVersion("2.5.2.0")]

namespace ExcelToPdf
{
    internal sealed class MainForm : Form
    {
        private static readonly Color Ink = ModernStyle.Ink;
        private static readonly Color Muted = ModernStyle.Muted;
        private static readonly Color Accent = ModernStyle.Accent;
        private static readonly Color Danger = ModernStyle.Danger;
        private static readonly string[] Modes =
            { "文件转 PDF", "PDF 拆分", "PDF 合并", "PDF 转图片", "PDF 转 Excel", "PDF 转 Word" };
        private static readonly string[] ModeHints =
        {
            "将 Excel、Word 或图片转为 PDF，可同时加盖公章和骑缝章",
            "按指定页码范围拆分，或将每一页另存为 PDF",
            "按列表从上到下的顺序合并 PDF",
            "将 PDF 的每一页导出为 PNG 或 JPG",
            "识别原 PDF 的表格边框和单元格，每页对应一个工作表",
            "重建段落、表格和分页，输出可编辑的 Word 文档"
        };

        private readonly ListView fileList = new ListView();
        private readonly DropSurface emptyList = new DropSurface();
        private readonly Label queueTitle = ModernStyle.Heading("文件列表", 15);
        private readonly Label optionsTitle = ModernStyle.Heading("盖章选项");
        private readonly Label description = new Label();
        private readonly Label status = new Label();
        private readonly ProgressBar progress = new ProgressBar();
        private readonly TextBox folderText = new TextBox();
        private readonly Button add = new ModernButton("添加文件", 99, ButtonStyle.Tinted);
        private readonly Button remove = new ModernButton("移除所选", 91);
        private readonly Button moveUp = new ModernButton("上移", 47);
        private readonly Button moveDown = new ModernButton("下移", 47);
        private readonly Button chooseFolder = new ModernButton("选择文件夹", 107);
        private readonly Button resetFolder = new ModernButton("恢复默认", 85);
        private readonly CheckBox useSeal = new ModernCheck("添加骑缝章");
        private readonly Button chooseSeal = new ModernButton("选择图片", 87);
        private readonly Label sealFile = new Label();
        private readonly NumericUpDown sealSize = new NumericUpDown
        {
            AccessibleName = "印章尺寸（毫米）",
            Minimum = 10,
            Maximum = 80,
            Value = 40,
            Width = 57
        };
        private readonly Button openFolder = new ModernButton("打开输出位置", 132);
        private readonly Button convert = new ModernButton("开始转换", 140, ButtonStyle.Primary);
        private readonly Button[] modeButtons = new Button[Modes.Length];
        private readonly Dictionary<Operation, ListViewItem[]> savedQueues = new Dictionary<Operation, ListViewItem[]>();
        private readonly TextBox pageRanges = new TextBox { AccessibleName = "拆分页码范围", Width = 230 };
        private readonly ComboBox imageFormat = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 76 };
        private readonly ComboBox imageDpi = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 106 };
        private readonly CheckBox useOcr = new ModernCheck("识别扫描页（OCR）") { Checked = true };
        private readonly CheckBox originalPages = new ModernCheck("保留原页为图片");
        private readonly Control[] settings = new Control[Modes.Length];
        private readonly CheckBox useStamp = new ModernCheck("添加公章");
        private readonly CheckBox keepStampFormat = new ModernCheck("保留原格式");
        private readonly Button configureStamp = new ModernButton("公章设置", 87);
        private readonly Label stampSummary = new Label { Dock = DockStyle.Fill, AutoEllipsis = true };
        private readonly RowStyle stampRowHeight = new RowStyle(SizeType.Absolute, 100);
        private Control stampRow;
        private Panel settingsContent;
        private StampSettings pdfStampOptions, nativeStampOptions;
        private Operation mode;
        private string outputFolder;
        private string sealPath;
        private bool busy;

        [STAThread]
        private static void Main(string[] args)
        {
            EmbeddedLibraries.Register();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm(args));
        }

        private MainForm(string[] args)
        {
            SuspendLayout();
            Text = "PDF 工具箱";
            Font = ModernStyle.Font(10);
            BackColor = ModernStyle.Canvas;
            ForeColor = Ink;
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(1056, 678);
            MinimumSize = new Size(870, 620);

            var shell = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, Padding = new Padding(27, 18, 27, 12), ColumnCount = 1, RowCount = 4
            };
            shell.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            shell.RowStyles.Add(new RowStyle(SizeType.Absolute, 94));
            shell.RowStyles.Add(new RowStyle(SizeType.Absolute, 62));
            shell.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            shell.RowStyles.Add(new RowStyle(SizeType.Absolute, 61));
            Controls.Add(shell);

            var header = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = Padding.Empty };
            header.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
            header.RowStyles.Add(new RowStyle(SizeType.Absolute, 25));
            header.Controls.Add(ModernStyle.Heading("PDF 工具箱", 29), 0, 0);
            description.ForeColor = Muted;
            description.Dock = DockStyle.Fill;
            description.TextAlign = ContentAlignment.MiddleLeft;
            description.AutoEllipsis = true;
            description.Margin = new Padding(1, 0, 0, 0);
            header.Controls.Add(description, 0, 1);
            shell.Controls.Add(header, 0, 0);
            shell.Controls.Add(CreateNavigation(), 0, 1);

            var workspace = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty };
            workspace.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            workspace.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 336));
            workspace.Controls.Add(CreateFilePanel(), 0, 0);
            workspace.Controls.Add(CreateOptionsPanel(), 1, 0);
            shell.Controls.Add(workspace, 0, 2);
            shell.Controls.Add(CreateFooter(), 0, 3);

            add.Click += delegate { PickFiles(); };
            remove.Click += delegate { RemoveSelected(); };
            moveUp.Click += delegate { MoveSelected(-1); };
            moveDown.Click += delegate { MoveSelected(1); };
            chooseFolder.Click += delegate { PickFolder(); };
            resetFolder.Click += delegate { SetOutputFolder(null); };
            chooseSeal.Click += delegate { PickSealImage(); };
            useSeal.CheckedChanged += delegate { JobSettingsChanged(); };
            useStamp.CheckedChanged += delegate { JobSettingsChanged(); };
            keepStampFormat.CheckedChanged += delegate { JobSettingsChanged(); };
            sealSize.ValueChanged += delegate { JobSettingsChanged(); };
            pageRanges.TextChanged += delegate { JobSettingsChanged(); };
            imageFormat.SelectedIndexChanged += delegate { JobSettingsChanged(); };
            imageDpi.SelectedIndexChanged += delegate { JobSettingsChanged(); };
            useOcr.CheckedChanged += delegate { JobSettingsChanged(); };
            originalPages.CheckedChanged += delegate { JobSettingsChanged(); };
            configureStamp.Click += delegate { EditStampSettings(); };
            openFolder.Click += delegate { OpenOutputFolder(); };
            convert.Click += delegate { StartConversion(); };
            FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (busy && e.CloseReason == CloseReason.UserClosing)
                {
                    e.Cancel = true;
                    status.Text = "转换进行中，请等待当前批次完成。";
                }
            };

            SetOutputFolder(null);
            SelectMode(args.Length > 0 && args.All(path => Toolbox.Supports(path, Operation.Split)) ?
                Operation.Split : Operation.ToPdf);
            if (args.Length > 0)
                Shown += delegate { AddFiles(args); };
            ResumeLayout(true);
        }

        private Control CreateNavigation()
        {
            var card = new RoundedPanel
            {
                Dock = DockStyle.Fill, Padding = new Padding(6), Radius = 22, Margin = new Padding(0, 0, 0, 13)
            };
            var tabs = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = Modes.Length, RowCount = 1, Margin = Padding.Empty };
            for (int index = 0; index < Modes.Length; index++)
            {
                int selected = index;
                tabs.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / Modes.Length));
                var button = new ModernButton(Modes[index], 120, ButtonStyle.Nav) { Dock = DockStyle.Fill, Margin = new Padding(2, 0, 2, 0) };
                button.Click += delegate { SelectMode((Operation)selected); };
                modeButtons[index] = button;
                tabs.Controls.Add(button, index, 0);
            }
            card.Controls.Add(tabs);
            return card;
        }

        private Control CreateFilePanel()
        {
            var card = new RoundedPanel
            {
                Dock = DockStyle.Fill, Padding = new Padding(18, 12, 18, 16), Margin = new Padding(0, 0, 14, 0)
            };
            var column = Stack(46, -1);
            var toolbar = new Panel { Dock = DockStyle.Fill, Margin = Padding.Empty };
            toolbar.Controls.Add(queueTitle);
            toolbar.Controls.Add(ButtonStrip(add, remove, moveUp, moveDown));
            column.Controls.Add(toolbar, 0, 0);

            var listArea = new Panel { Dock = DockStyle.Fill, Margin = Padding.Empty, BackColor = ModernStyle.Paper };
            fileList.Dock = DockStyle.Fill;
            fileList.View = View.Details;
            fileList.FullRowSelect = true;
            fileList.ShowItemToolTips = true;
            fileList.HideSelection = false;
            fileList.BorderStyle = BorderStyle.None;
            fileList.OwnerDraw = true;
            fileList.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            fileList.Columns.Add("源文件");
            fileList.Columns.Add("状态");
            fileList.Columns.Add("输出");
            var metrics = new ImageList { ImageSize = new Size(1, 30) };
            metrics.Images.Add(new Bitmap(1, 30));
            fileList.SmallImageList = metrics;
            FormClosed += delegate { metrics.Dispose(); };
            fileList.DrawColumnHeader += DrawFileHeader;
            fileList.DrawSubItem += DrawFileItem;
            fileList.Resize += delegate
            {
                fileList.Columns[0].Width = Math.Max(125, (int)(fileList.ClientSize.Width * .49));
                fileList.Columns[1].Width = Math.Max(98, Font.Height * 6);
                fileList.Columns[2].Width = Math.Max(88, fileList.ClientSize.Width -
                    fileList.Columns[0].Width - fileList.Columns[1].Width - SystemInformation.VerticalScrollBarWidth);
            };
            fileList.SelectedIndexChanged += delegate { RefreshControls(); };
            fileList.ItemActivate += delegate { OpenSelected(); };
            fileList.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Delete && !busy)
                    RemoveSelected();
            };
            emptyList.Click += delegate { if (!busy) PickFiles(); };
            listArea.Controls.Add(fileList);
            listArea.Controls.Add(emptyList);
            EnableFileDrop(fileList);
            EnableFileDrop(emptyList);
            column.Controls.Add(listArea, 0, 1);
            card.Controls.Add(column);
            return card;
        }

        private void DrawFileHeader(object sender, DrawListViewColumnHeaderEventArgs e)
        {
            using (var fill = new SolidBrush(ModernStyle.Field))
                e.Graphics.FillRectangle(fill, e.Bounds);
            Rectangle area = PadCell(e.Bounds);
            TextRenderer.DrawText(e.Graphics, e.Header.Text, Font, area, Muted,
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
        }

        private void DrawFileItem(object sender, DrawListViewSubItemEventArgs e)
        {
            if (e.Bounds.Width < 3 || e.Bounds.Height < 1)
                return;
            using (var fill = new SolidBrush(e.Item.Selected ? ModernStyle.BlueWash : ModernStyle.Paper))
                e.Graphics.FillRectangle(fill, e.Bounds);
            using (var pen = new Pen(ModernStyle.Field))
                e.Graphics.DrawLine(pen, e.Bounds.Left, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);
            TextRenderer.DrawText(e.Graphics, e.SubItem.Text, Font, PadCell(e.Bounds),
                e.ColumnIndex == 1 ? e.SubItem.ForeColor : Ink,
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
        }

        private static Rectangle PadCell(Rectangle area)
        {
            return new Rectangle(area.Left + 10, area.Top, Math.Max(0, area.Width - 20), area.Height);
        }

        private Control CreateOptionsPanel()
        {
            var card = new RoundedPanel { Dock = DockStyle.Fill, Padding = new Padding(17, 12, 17, 12), Margin = Padding.Empty };
            var column = Stack(33, 39, 39, 17, 32, -1);
            column.Controls.Add(ModernStyle.Heading("保存位置"), 0, 0);
            folderText.ReadOnly = true;
            folderText.AccessibleName = "保存位置";
            column.Controls.Add(ModernStyle.Input(folderText, true), 0, 1);
            FlowLayoutPanel folders = ButtonStrip(chooseFolder, resetFolder);
            folders.Dock = DockStyle.Left;
            chooseFolder.Margin = Padding.Empty;
            column.Controls.Add(folders, 0, 2);
            var divider = new Panel { Dock = DockStyle.Top, Height = 1, BackColor = ModernStyle.Line, Margin = new Padding(0, 9, 0, 0) };
            column.Controls.Add(divider, 0, 3);
            column.Controls.Add(optionsTitle, 0, 4);

            var settingsViewport = new Panel
            {
                Dock = DockStyle.Fill, Margin = Padding.Empty, AutoScroll = true, BackColor = ModernStyle.Paper
            };
            settingsContent = new Panel { Dock = DockStyle.Top, Margin = Padding.Empty, Height = 200 };
            settings[(int)Operation.ToPdf] = CreateStampAndSealSettings();
            settings[(int)Operation.Merge] = settings[(int)Operation.ToPdf];
            settings[(int)Operation.Split] = CreateSplitSettings();
            settings[(int)Operation.ToImages] = CreateImageSettings();
            settings[(int)Operation.ToExcel] = CreateOcrSettings();
            settings[(int)Operation.ToWord] = settings[(int)Operation.ToExcel];
            settingsContent.Controls.AddRange(settings.Distinct().ToArray());
            settingsViewport.Controls.Add(settingsContent);
            column.Controls.Add(settingsViewport, 0, 5);
            card.Controls.Add(column);
            return card;
        }

        private Control CreateFooter()
        {
            var footer = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 11, 0, 0), Margin = Padding.Empty };
            var feedback = Stack(29, 8);
            feedback.Padding = new Padding(1, 1, 20, 0);
            status.ForeColor = Muted;
            status.Dock = DockStyle.Fill;
            status.TextAlign = ContentAlignment.MiddleLeft;
            status.AutoEllipsis = true;
            progress.Dock = DockStyle.Fill;
            progress.Margin = Padding.Empty;
            progress.Visible = false;
            feedback.Controls.Add(status, 0, 0);
            feedback.Controls.Add(progress, 0, 1);
            footer.Controls.Add(feedback);
            openFolder.Height = convert.Height = 39;
            footer.Controls.Add(ButtonStrip(openFolder, convert));
            return footer;
        }

        private Control CreateSplitSettings()
        {
            var panel = Stack(25, 40, 48);
            panel.Controls.Add(ModernStyle.Heading("页码范围", 10), 0, 0);
            panel.Controls.Add(ModernStyle.Input(pageRanges, true), 0, 1);
            panel.Controls.Add(Hint("留空则逐页拆分。例如 1-3,5 可导出两份 PDF。"), 0, 2);
            return panel;
        }

        private Control CreateImageSettings()
        {
            var panel = Stack(42, 42);
            var formats = LabeledInput("图片格式", imageFormat);
            var dpis = LabeledInput("分辨率", imageDpi);
            imageFormat.Items.AddRange(new object[] { "PNG", "JPG" });
            imageDpi.Items.AddRange(new object[] { "96 DPI", "150 DPI", "200 DPI", "300 DPI" });
            imageFormat.SelectedIndex = 0;
            imageDpi.SelectedIndex = 1;
            panel.Controls.Add(formats, 0, 0);
            panel.Controls.Add(dpis, 0, 1);
            return panel;
        }

        private Control CreateOcrSettings()
        {
            var panel = Stack(36, 36, 49);
            panel.Controls.Add(useOcr, 0, 0);
            panel.Controls.Add(originalPages, 0, 1);
            panel.Controls.Add(Hint("保留原页时，印章和版面随页面图片保留。"), 0, 2);
            return panel;
        }

        private Control CreateStampAndSealSettings()
        {
            var panel = Stack(100, -1);
            panel.RowStyles.RemoveAt(0);
            panel.RowStyles.Insert(0, stampRowHeight);

            var whole = Stack(36, 26, 34);
            whole.Controls.Add(ActionLine(useStamp, configureStamp), 0, 0);
            stampSummary.ForeColor = Muted;
            stampSummary.TextAlign = ContentAlignment.MiddleLeft;
            whole.Controls.Add(stampSummary, 0, 1);
            keepStampFormat.Margin = Padding.Empty;
            whole.Controls.Add(keepStampFormat, 0, 2);
            stampRow = whole;
            panel.Controls.Add(whole, 0, 0);

            var seam = Stack(36, 26, 38);
            seam.Controls.Add(ActionLine(useSeal, chooseSeal), 0, 0);
            sealFile.Dock = DockStyle.Fill;
            sealFile.ForeColor = Muted;
            sealFile.TextAlign = ContentAlignment.MiddleLeft;
            sealFile.AutoEllipsis = true;
            seam.Controls.Add(sealFile, 0, 1);
            seam.Controls.Add(LabeledInput("尺寸（毫米）", sealSize), 0, 2);
            panel.Controls.Add(seam, 0, 1);
            return panel;
        }

        private static Control ActionLine(Control check, Control button)
        {
            var row = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, ColumnCount = 2, RowCount = 1 };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            check.Anchor = AnchorStyles.Left;
            check.Margin = Padding.Empty;
            button.Anchor = AnchorStyles.Right;
            button.Margin = Padding.Empty;
            row.Controls.Add(check, 0, 0);
            row.Controls.Add(button, 1, 0);
            return row;
        }

        private static Control LabeledInput(string name, Control input)
        {
            var row = new TableLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, ColumnCount = 2, RowCount = 1 };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 114));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            row.Controls.Add(ModernStyle.Heading(name, 10), 0, 0);
            input.AccessibleName = name;
            row.Controls.Add(ModernStyle.Input(input, true), 1, 0);
            return row;
        }

        private static Label Hint(string text)
        {
            return new Label
            {
                Text = text, Dock = DockStyle.Fill, ForeColor = Muted, TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true, Margin = Padding.Empty
            };
        }

        private static TableLayoutPanel Stack(params int[] heights)
        {
            var table = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, ColumnCount = 1, RowCount = heights.Length, Margin = Padding.Empty
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            foreach (int height in heights)
                table.RowStyles.Add(height < 0 ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.Absolute, height));
            return table;
        }

        private void EditStampSettings()
        {
            string[] paths = Rows().Select(row => (string)row.Tag).ToArray();
            string preview = fileList.SelectedItems.Count == 1 ? (string)fileList.SelectedItems[0].Tag : null;
            bool native = KeepsStampFormat;
            using (var dialog = new StampDialog(ActiveStampSettings, paths, preview, !native))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;
                if (native)
                    nativeStampOptions = dialog.Result;
                else
                    pdfStampOptions = dialog.Result;
                JobSettingsChanged();
            }
        }

        private void SelectMode(Operation selected)
        {
            if (busy)
                return;
            if (selected != mode)
            {
                savedQueues[mode] = Rows().ToArray();
                fileList.Items.Clear();
                mode = selected;
                ListViewItem[] items;
                if (savedQueues.TryGetValue(selected, out items))
                    fileList.Items.AddRange(items);
            }
            foreach (Control control in settings.Distinct())
                control.Visible = control == settings[(int)mode];
            for (int index = 0; index < modeButtons.Length; index++)
                ((ModernButton)modeButtons[index]).Active = index == (int)mode;
            description.Text = ModeHints[(int)mode];
            emptyList.Text = mode == Operation.ToPdf ? "支持 Excel、Word、图片和需要盖章的 PDF" : "支持批量选择 PDF 文件";
            optionsTitle.Text = CanSeal ? "盖章选项" : mode == Operation.Split ? "拆分设置" :
                mode == Operation.ToImages ? "图片设置" : "识别设置";
            stampRow.Visible = mode == Operation.ToPdf;
            using (Graphics dpi = CreateGraphics())
            {
                float scale = dpi.DpiY / 96F;
                stampRowHeight.Height = mode == Operation.ToPdf ? 100 * scale : 0;
                settingsContent.Height = (int)Math.Ceiling((mode == Operation.ToPdf ? 200 : 128) * scale);
            }
            moveUp.Visible = moveDown.Visible = mode == Operation.Merge;
            status.Text = "";
            progress.Visible = false;
            RefreshControls();
        }


        private static FlowLayoutPanel ButtonStrip(params Button[] buttons)
        {
            var strip = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                Margin = Padding.Empty,
                Padding = new Padding(0, 4, 0, 0)
            };
            strip.Controls.AddRange(buttons);
            return strip;
        }

        private void EnableFileDrop(Control target)
        {
            target.AllowDrop = true;
            target.DragEnter += delegate(object sender, DragEventArgs e)
            {
                e.Effect = !busy && e.Data.GetDataPresent(DataFormats.FileDrop)
                    ? DragDropEffects.Copy : DragDropEffects.None;
                if (target == emptyList)
                    emptyList.Highlight = e.Effect == DragDropEffects.Copy;
            };
            if (target == emptyList)
                target.DragLeave += delegate { emptyList.Highlight = false; };
            target.DragDrop += delegate(object sender, DragEventArgs e)
            {
                emptyList.Highlight = false;
                if (!busy)
                    AddFiles((string[])e.Data.GetData(DataFormats.FileDrop));
            };
        }

        private void PickFiles()
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "选择文件",
                Filter = mode == Operation.ToPdf ?
                    "Excel、Word、图片和 PDF|*.xlsx;*.xls;*.xlsm;*.xlsb;*.docx;*.doc;*.docm;*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff;*.pdf" :
                    "PDF 文件 (*.pdf)|*.pdf",
                Multiselect = true,
                CheckFileExists = true
            })
            {
                if (dialog.ShowDialog(this) == DialogResult.OK)
                    AddFiles(dialog.FileNames);
            }
        }

        private void AddFiles(IEnumerable<string> paths)
        {
            int added = 0;
            int skipped = 0;
            var existing = new HashSet<string>(Rows().Select(row => (string)row.Tag),
                StringComparer.OrdinalIgnoreCase);
            fileList.BeginUpdate();
            try
            {
                foreach (string path in paths)
                {
                    if (!File.Exists(path) || !Toolbox.Supports(path, mode))
                    {
                        skipped++;
                        continue;
                    }

                    string fullPath = Path.GetFullPath(path);
                    if (!existing.Add(fullPath))
                        continue;

                    var row = new ListViewItem(new[] { Path.GetFileName(fullPath), "待处理", "" });
                    row.Tag = fullPath;
                    row.ToolTipText = fullPath;
                    fileList.Items.Add(row);
                    added++;
                }
            }
            finally
            {
                fileList.EndUpdate();
            }

            if (added > 0 || skipped > 0)
            {
                progress.Visible = false;
                status.Text = "已添加 " + added + " 个文件";
                if (skipped > 0)
                    status.Text += "，已跳过 " + skipped + " 个不支持的项目";
            }
            RefreshControls();
        }

        private void RemoveSelected()
        {
            foreach (ListViewItem row in fileList.SelectedItems.Cast<ListViewItem>().ToArray())
                row.Remove();
            if (mode == Operation.Merge)
                ResetCompleted();
            progress.Visible = false;
            status.Text = fileList.Items.Count == 0 ? "请选择要处理的文件" : "已移除所选文件";
            RefreshControls();
        }

        private void MoveSelected(int step)
        {
            if (busy || fileList.SelectedItems.Count != 1)
                return;
            ListViewItem item = fileList.SelectedItems[0];
            int target = item.Index + step;
            if (target < 0 || target >= fileList.Items.Count)
                return;
            fileList.Items.Remove(item);
            fileList.Items.Insert(target, item);
            item.Selected = item.Focused = true;
            item.EnsureVisible();
            ResetCompleted();
            RefreshControls();
        }

        private void PickFolder()
        {
            using (var dialog = new FolderBrowserDialog
            {
                Description = "选择 PDF 保存文件夹",
                ShowNewFolderButton = true,
                SelectedPath = outputFolder ?? ""
            })
            {
                if (dialog.ShowDialog(this) == DialogResult.OK)
                    SetOutputFolder(dialog.SelectedPath);
            }
        }

        private void SetOutputFolder(string directory)
        {
            outputFolder = directory;
            folderText.Text = outputFolder ?? "与源文件放在同一文件夹";
            RefreshControls();
        }

        private void PickSealImage()
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "选择印章图片",
                Filter = "印章图片 (*.png;*.jpg;*.jpeg)|*.png;*.jpg;*.jpeg",
                CheckFileExists = true
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    using (var image = new PdfSeal(dialog.FileName, (double)sealSize.Value))
                        sealPath = dialog.FileName;
                    JobSettingsChanged();
                }
                catch (Exception error)
                {
                    MessageBox.Show(this, DescribeError(error), "印章图片", MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }
        }

        private void ResetCompleted()
        {
            foreach (ListViewItem row in Rows().Where(Succeeded))
                UpdateRow(row, "待处理", null, null, Muted);
        }

        private void JobSettingsChanged()
        {
            ResetCompleted();
            progress.Visible = false;
            status.Text = StampEnabled && ActiveStampSettings == null ? "请打开公章设置，选择印章并确认位置" :
                (CanSeal && useSeal.Checked && sealPath == null ? "请选择骑缝章图片" :
                    fileList.Items.Count == 0 ? "请选择要处理的文件" : "处理设置已更新");
            RefreshControls();
        }

        private bool CanSeal { get { return mode == Operation.ToPdf || mode == Operation.Merge; } }
        private bool StampEnabled { get { return mode == Operation.ToPdf && useStamp.Checked; } }
        private bool KeepsStampFormat { get { return StampEnabled && keepStampFormat.Checked && !useSeal.Checked; } }
        private StampSettings ActiveStampSettings { get { return KeepsStampFormat ? nativeStampOptions : pdfStampOptions; } }

        private IEnumerable<ListViewItem> Rows()
        {
            return fileList.Items.Cast<ListViewItem>();
        }

        private static bool Succeeded(ListViewItem row)
        {
            return row.SubItems[2].Tag is JobResult;
        }

        private void RefreshControls()
        {
            bool empty = fileList.Items.Count == 0;
            queueTitle.Text = empty ? "文件列表" : "文件列表 · " + fileList.Items.Count;
            emptyList.Visible = empty;
            fileList.Visible = !empty;
            add.Enabled = !busy;
            remove.Enabled = !busy && fileList.SelectedItems.Count > 0;
            moveUp.Enabled = !busy && fileList.SelectedIndices.Count == 1 && fileList.SelectedIndices[0] > 0;
            moveDown.Enabled = !busy && fileList.SelectedIndices.Count == 1 && fileList.SelectedIndices[0] < fileList.Items.Count - 1;
            foreach (Button button in modeButtons)
                button.Enabled = !busy;
            chooseFolder.Enabled = !busy;
            resetFolder.Enabled = !busy && outputFolder != null;
            useSeal.Enabled = !busy;
            chooseSeal.Enabled = !busy && useSeal.Checked;
            sealSize.Enabled = !busy && useSeal.Checked;
            sealFile.Text = useSeal.Checked ? Path.GetFileName(sealPath) ?? "支持 PNG、JPG" : "沿多页 PDF 的右边缘分片盖章";
            pageRanges.Enabled = imageFormat.Enabled = imageDpi.Enabled = originalPages.Enabled = !busy;
            useOcr.Enabled = !busy && !originalPages.Checked;
            bool canKeepFormat = StampEnabled && !useSeal.Checked &&
                Rows().All(row => Toolbox.SupportsNativeStamp((string)row.Tag));
            if (mode == Operation.ToPdf && !canKeepFormat && keepStampFormat.Checked)
                keepStampFormat.Checked = false;
            keepStampFormat.Enabled = !busy && canKeepFormat;
            useStamp.Enabled = !busy;
            configureStamp.Enabled = !busy && StampEnabled;
            StampSettings stamp = ActiveStampSettings;
            stampSummary.Text = !StampEnabled ? "在预览中拖动定位" : stamp == null ? "选择印章并预览位置" :
                Path.GetFileName(stamp.ImagePath) + "  ·  " + stamp.Width.ToString("0.##") + " × " +
                stamp.Height.ToString("0.##") + " 毫米";
            openFolder.Enabled = outputFolder != null || Rows().Any(Succeeded);
            convert.Enabled = !busy && (!StampEnabled || stamp != null) &&
                (!CanSeal || !useSeal.Checked || sealPath != null) &&
                Rows().Any(row => !Succeeded(row)) && (mode != Operation.Merge || fileList.Items.Count >= 2);
            convert.Text = mode == Operation.Merge ? (useSeal.Checked ? "合并并盖章" : "开始合并") :
                mode == Operation.Split ? "开始拆分" : KeepsStampFormat ? "开始盖章" :
                (StampEnabled || (mode == Operation.ToPdf && useSeal.Checked) ? "转换并盖章" : "开始转换");
        }

        private void StartConversion()
        {
            if (!convert.Enabled)
                return;

            var batch = Rows().Where(row => mode == Operation.Merge || !Succeeded(row)).ToArray();
            var sources = batch.Select(row => (string)row.Tag).ToArray();
            var options = new JobOptions
            {
                Mode = mode,
                Destination = outputFolder,
                Ranges = pageRanges.Text,
                SealPath = CanSeal && useSeal.Checked ? sealPath : null,
                SealSize = (double)sealSize.Value,
                Dpi = new[] { 96, 150, 200, 300 }[imageDpi.SelectedIndex],
                Jpeg = imageFormat.SelectedIndex == 1,
                Ocr = useOcr.Checked,
                OriginalPages = originalPages.Checked,
                Stamp = StampEnabled ? ActiveStampSettings : null,
                KeepStampFormat = KeepsStampFormat
            };
            busy = true;
            foreach (ListViewItem row in batch)
                UpdateRow(row, "待处理", null, null, Muted);
            progress.Maximum = batch.Length;
            progress.Value = 0;
            progress.Visible = true;
            status.Text = "正在准备文件…";
            RefreshControls();

            var worker = new Thread(delegate() { RunBatch(batch, sources, options); });
            worker.IsBackground = true;
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }

        private void RunBatch(ListViewItem[] batch, string[] sources, JobOptions options)
        {
            int completed = 0;
            try
            {
                using (var engine = new Toolbox(options))
                {
                    bool merging = options.Mode == Operation.Merge;
                    int jobs = merging ? 1 : sources.Length;
                    for (int i = 0; i < jobs; i++)
                    {
                        int index = i;
                        ListViewItem[] affected = merging ? batch : new[] { batch[index] };
                        BeginInvoke((Action)delegate
                        {
                            status.Text = merging ? "正在合并 " + batch.Length + " 个文件…" :
                                "正在处理 " + (index + 1) + " / " + batch.Length + "…";
                            foreach (ListViewItem row in affected)
                                UpdateRow(row, "处理中", null, null, Accent);
                        });
                        JobResult result = null;
                        string failure = null;
                        try
                        {
                            result = engine.Process(merging ? sources : new[] { sources[index] });
                            completed += affected.Length;
                        }
                        catch (Exception error)
                        {
                            failure = DescribeError(error);
                        }
                        BeginInvoke((Action)delegate
                        {
                            foreach (ListViewItem row in affected)
                                UpdateRow(row, result == null ? "失败" : result.Status, result, failure, result == null ? Danger : Accent);
                            progress.Value = merging ? batch.Length : index + 1;
                            RefreshControls();
                        });
                    }
                }
            }
            catch (Exception error)
            {
                string message = DescribeError(error);
                BeginInvoke((Action)delegate
                {
                    foreach (ListViewItem row in batch.Where(row => !Succeeded(row)))
                        UpdateRow(row, "失败", null, message, Danger);
                });
            }
            finally
            {
                BeginInvoke((Action)delegate
                {
                    progress.Value = batch.Length;
                    int failed = batch.Length - completed;
                    status.Text = options.Mode == Operation.Merge && failed == 0 ? "合并完成，双击条目打开 PDF" :
                        "已处理 " + completed + " 个文件" +
                        (failed == 0 ? "，双击条目打开结果" : "，" + failed + " 个失败，双击失败条目查看原因");
                    busy = false;
                    RefreshControls();
                });
            }
        }

        private static void UpdateRow(ListViewItem row, string state, JobResult result, string failure, Color color)
        {
            row.UseItemStyleForSubItems = false;
            row.SubItems[1].Text = state;
            row.SubItems[1].ForeColor = color;
            row.SubItems[2].Text = result != null ? Path.GetFileName(result.Path) : failure ?? "";
            row.SubItems[2].Tag = result;
            row.ToolTipText = result != null ? result.Path + (result.Details == null ? "" : "\n" + result.Details) :
                failure ?? (string)row.Tag;
        }

        private static string DescribeError(Exception error)
        {
            if (error is UnauthorizedAccessException)
                return "无法写入输出文件夹。请选择有写入权限的保存位置。";
            if (error is COMException)
                return "Office 程序无法处理该文件。请检查文件是否加密、损坏或受到编辑保护。\n" + error.Message;
            return error.Message;
        }

        private void OpenSelected()
        {
            if (fileList.SelectedItems.Count == 0)
                return;
            ListViewItem row = fileList.SelectedItems[0];
            var result = (JobResult)row.SubItems[2].Tag;
            if (result != null)
                Launch(result.Path);
            else if (!String.IsNullOrEmpty(row.SubItems[2].Text))
                MessageBox.Show(this, row.SubItems[2].Text, row.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void OpenOutputFolder()
        {
            ListViewItem row = fileList.SelectedItems.Cast<ListViewItem>().FirstOrDefault(Succeeded)
                ?? Rows().FirstOrDefault(Succeeded);
            var result = row == null ? null : (JobResult)row.SubItems[2].Tag;
            string directory = result == null ? outputFolder :
                (Directory.Exists(result.Path) ? result.Path : Path.GetDirectoryName(result.Path));
            if (directory != null)
                Launch(directory);
        }

        private void Launch(string path)
        {
            try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); }
            catch (Exception error)
            {
                MessageBox.Show(this, "无法打开此位置或文件。\n" + error.Message, Text,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
    }
}
