using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace ExcelToPdf
{
    internal sealed class ExcelPdf : IDisposable
    {
        private const int DisableMacros = 3;
        private const int PdfFormat = 0;
        private readonly dynamic application;
        private readonly dynamic workbooks;

        public ExcelPdf()
        {
            Exception startupError = null;
            foreach (string programId in new[] { "Excel.Application", "KET.Application" })
            {
                dynamic candidate = null;
                try
                {
                    Type engineType = Type.GetTypeFromProgID(programId);
                    if (engineType == null)
                        continue;

                    candidate = Activator.CreateInstance(engineType);
                    candidate.DisplayAlerts = false;
                    candidate.AutomationSecurity = DisableMacros;
                    candidate.EnableEvents = false;
                    workbooks = candidate.Workbooks;
                    application = candidate;
                    return;
                }
                catch (Exception error)
                {
                    startupError = error;
                    Quit((object)candidate);
                }
            }

            throw new InvalidOperationException(
                "无法启动表格程序。请确认已安装并能正常打开 Microsoft Excel 或 WPS 表格。", startupError);
        }

        public static bool Supports(string path)
        {
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".xlsx":
                case ".xls":
                case ".xlsm":
                case ".xlsb":
                    return !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);
                default:
                    return false;
            }
        }

        public void Export(string sourcePath, string destination)
        {
            dynamic book = Open(sourcePath, true);
            try
            {
                book.ExportAsFixedFormat(PdfFormat, destination, 0, false, false);
            }
            finally { Close((object)book); }
        }

        public int AddStamp(string path, DocumentStamp stamp, string source)
        {
            dynamic book = Open(path, false);
            try
            {
                if ((bool)book.ReadOnly)
                    throw new InvalidOperationException("这份 Excel 文件以只读方式打开，无法添加公章。");
                dynamic sheets = book.Worksheets;
                try
                {
                    List<int> visible = VisibleSheets((object)sheets);
                    int[] selected = stamp.Settings.Selected(visible.Count, "可见工作表", source);
                    string cell = stamp.Settings.Cell;
                    if (!StampSettings.ValidCell(cell))
                        throw new ArgumentException("请输入单个 Excel 单元格地址，例如 A1 或 F18。");
                    string image = stamp.OfficeImage();
                    foreach (int index in selected)
                    {
                        dynamic sheet = sheets.Item(visible[index - 1]);
                        dynamic anchor = null;
                        dynamic shape = null;
                        try
                        {
                            PointF position;
                            if (!stamp.Settings.TryPosition(source, index, out position))
                            {
                                anchor = sheet.Range[cell];
                                position = new PointF((float)((double)anchor.Left + StampSettings.InPoints(stamp.Settings.X)),
                                    (float)((double)anchor.Top + StampSettings.InPoints(stamp.Settings.Y)));
                            }
                            float width = (float)StampSettings.InPoints(stamp.Settings.Width);
                            float height = (float)StampSettings.InPoints(stamp.Settings.Height);
                            shape = sheet.Shapes.AddPicture(image, 0, -1, position.X, position.Y, width, height);
                            shape.Placement = 3; // xlFreeFloating
                            // WPS can quantize the coordinates and size passed to AddPicture.
                            // Set them again on the placed shape to honor the saved preview position.
                            shape.LockAspectRatio = 0;
                            shape.Width = width;
                            shape.Height = height;
                            shape.Left = position.X;
                            shape.Top = position.Y;
                        }
                        finally
                        {
                            Release((object)shape);
                            Release((object)anchor);
                            Release((object)sheet);
                        }
                    }
                    book.Save();
                    return selected.Length;
                }
                finally { Release((object)sheets); }
            }
            finally { Close((object)book); }
        }

        private static List<int> VisibleSheets(object collection)
        {
            dynamic sheets = collection;
            var result = new List<int>();
            for (int i = 1; i <= (int)sheets.Count; i++)
            {
                dynamic sheet = sheets.Item(i);
                try { if ((int)sheet.Visible == -1) result.Add(i); }
                finally { Release((object)sheet); }
            }
            return result;
        }

        public StampPreview PreviewSheet(string path, int index, string address, string cell, string directory)
        {
            dynamic book = Open(path, true);
            dynamic sheets = null, sheet = null, setup = null, region = null, anchor = null, first = null, second = null;
            try
            {
                sheets = book.Worksheets;
                List<int> available = VisibleSheets((object)sheets);
                if (available.Count == 0)
                    throw new InvalidDataException("这个文件没有可见工作表。");
                index = Math.Max(1, Math.Min(index, available.Count));
                sheet = sheets.Item(available[index - 1]);
                setup = sheet.PageSetup;
                string printArea = (string)setup.PrintArea;
                region = SheetRegion((object)sheet, address, printArea);
                var bounds = new RectangleF((float)(double)region.Left, (float)(double)region.Top,
                    (float)(double)region.Width, (float)(double)region.Height);
                if (bounds.Width < 32 || bounds.Height < 32)
                    throw new InvalidDataException("工作表预览范围太小。请增加一些行或列后重试。");
                if (bounds.Width > 4500 || bounds.Height > 6000)
                    throw new InvalidDataException("工作表范围较大，请缩小预览范围，例如 A1:K50。");
                anchor = sheet.Range[StampSettings.ValidCell(cell) ? cell : "A1"];
                var excelOrigin = new PointF((float)(double)anchor.Left, (float)(double)anchor.Top);

                int firstRow = (int)region.Row, firstCol = (int)region.Column;
                setup.PrintArea = RegionAddress(firstRow, firstCol, firstRow + (int)region.Rows.Count - 1,
                    firstCol + (int)region.Columns.Count - 1);
                setup.PrintTitleRows = "";
                setup.PrintTitleColumns = "";
                setup.Zoom = false;
                setup.FitToPagesWide = 1;
                setup.FitToPagesTall = 1;
                setup.CenterHorizontally = false;
                setup.CenterVertically = false;
                setup.Orientation = bounds.Width > bounds.Height ? 2 : 1;
                sheet.ResetAllPageBreaks();

                string plain = Path.Combine(directory, "sheet.pdf");
                string calibrated = Path.Combine(directory, "markers.pdf");
                Color leftColor = Color.FromArgb(237, 37, 129);
                Color rightColor = Color.FromArgb(41, 181, 127);
                float markerSize = Math.Min(16, 0.16F * Math.Min(bounds.Width, bounds.Height));
                string title = (string)sheet.Name;
                first = AddPreviewMarker((object)sheet, new PointF(bounds.Left + bounds.Width * 0.10F,
                    bounds.Top + bounds.Height * 0.10F), markerSize, leftColor, Path.Combine(directory, "reference1.png"));
                second = AddPreviewMarker((object)sheet, new PointF(bounds.Left + bounds.Width * 0.78F,
                    bounds.Top + bounds.Height * 0.78F), markerSize, rightColor, Path.Combine(directory, "reference2.png"));
                PointF firstOrigin = new PointF((float)first.Left, (float)first.Top);
                PointF secondOrigin = new PointF((float)second.Left, (float)second.Top);
                sheet.ExportAsFixedFormat(PdfFormat, calibrated, 0, false, false);
                string issue = "已显示工作表，但此范围无法定位。可选择较小范围后重新预览。";
                using (var pdf = new Pdfium.Document(calibrated))
                {
                    if (pdf.Count == 1)
                    {
                        using (Pdfium.Page page = pdf.OpenPage(0))
                        {
                            PointF printedFirst, printedSecond;
                            if (page.TryRemovePreviewMarkers(leftColor, rightColor, out printedFirst, out printedSecond))
                            {
                                // Render the calibrated PDF after removing the two reference pictures.
                                // Exporting the sheet a second time can change WPS print scaling.
                                try
                                {
                                    var map = new SheetPreviewMap(bounds, firstOrigin, secondOrigin, printedFirst, printedSecond);
                                    return StampPreview.RenderSheet(page, available.Count, index, title, map, excelOrigin);
                                }
                                catch (InvalidDataException error) { issue = error.Message; }
                            }
                        }
                    }
                    else
                        issue = "当前范围跨多张打印页，预览显示第一页。可缩小范围后定位公章。";
                }

                first.Delete();
                second.Delete();
                sheet.ExportAsFixedFormat(PdfFormat, plain, 0, false, false);
                using (var pdf = new Pdfium.Document(plain))
                {
                    if (pdf.Count == 0)
                        throw new InvalidDataException("这个范围没有可预览的内容。");
                    using (Pdfium.Page page = pdf.OpenPage(0))
                        return new StampPreview(page.Render(144, 2300), new SizeF((float)page.Width, (float)page.Height),
                            available.Count, index, title, null, excelOrigin, issue);
                }
            }
            finally
            {
                Release((object)first);
                Release((object)second);
                Release((object)anchor);
                Release((object)region);
                Release((object)setup);
                Release((object)sheet);
                Release((object)sheets);
                Close((object)book);
            }
        }

        private static object SheetRegion(object worksheet, string requested, string printArea)
        {
            dynamic sheet = worksheet;
            string text = (requested ?? "").Trim().ToUpperInvariant();
            if (text.Length != 0)
            {
                if (!Regex.IsMatch(text, @"^\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}:\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}$"))
                    throw new ArgumentException("请输入连续的工作表范围，例如 A1:K50。");
                return sheet.Range[text];
            }

            dynamic baseRange = null;
            if (!String.IsNullOrEmpty(printArea) && printArea.IndexOf(',') < 0)
                baseRange = sheet.Range[printArea];
            if ((object)baseRange == null)
                baseRange = sheet.UsedRange;
            try
            {
                int row = (int)baseRange.Row, column = (int)baseRange.Column;
                int lastRow = row + (int)baseRange.Rows.Count - 1, lastColumn = column + (int)baseRange.Columns.Count - 1;
                if ((double)baseRange.Width < 180)
                    lastColumn = Math.Min((int)sheet.Columns.Count, Math.Max(lastColumn, column + 4));
                if ((double)baseRange.Height < 180)
                    lastRow = Math.Min((int)sheet.Rows.Count, Math.Max(lastRow, row + 13));
                return sheet.Range[RegionAddress(row, column, lastRow, lastColumn)];
            }
            finally { Release((object)baseRange); }
        }

        private static string RegionAddress(int row, int col, int lastRow, int lastCol)
        {
            return "$" + EditableOffice.ColumnName(col) + "$" + row + ":$" + EditableOffice.ColumnName(lastCol) + "$" + lastRow;
        }

        private static object AddPreviewMarker(object worksheet, PointF location, float size, Color color, string imagePath)
        {
            using (var image = new Bitmap(56, 56, PixelFormat.Format24bppRgb))
            using (Graphics graphics = Graphics.FromImage(image))
            {
                graphics.Clear(color);
                graphics.FillRectangle(Brushes.Blue, 28, 0, 28, 28);
                graphics.FillRectangle(Brushes.Yellow, 0, 28, 28, 28);
                graphics.FillRectangle(Brushes.Cyan, 28, 28, 28, 28);
                image.Save(imagePath, ImageFormat.Png);
            }
            dynamic sheet = worksheet;
            return sheet.Shapes.AddPicture(imagePath, 0, -1, location.X, location.Y, size, size);
        }

        private object Open(string path, bool readOnly)
        {
            object missing = Type.Missing;
            // Empty passwords prevent an ordinary password prompt in Excel.
            return workbooks.Open(path, 0, readOnly, missing, "", "", true,
                missing, missing, false, false, missing, false);
        }

        private static void Close(object value)
        {
            if (value == null)
                return;
            try { ((dynamic)value).Close(false); }
            catch (COMException) { }
            finally { Release(value); }
        }

        public void Dispose()
        {
            Release((object)workbooks);
            Quit((object)application);
        }

        private static void Quit(object engine)
        {
            if (engine == null)
                return;

            try { ((dynamic)engine).Quit(); }
            catch (COMException) { }
            finally { Release(engine); }
        }

        private static void Release(object value)
        {
            if (value == null || !Marshal.IsComObject(value))
                return;
            try { Marshal.FinalReleaseComObject(value); }
            catch (COMException) { }
            catch (InvalidComObjectException) { }
        }
    }
}
