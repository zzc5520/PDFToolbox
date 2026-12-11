using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace ExcelToPdf
{
    internal enum PageAnchor { TopLeft, TopRight, BottomLeft, BottomRight }

    internal sealed class StampSettings
    {
        public string ImagePath, Targets = "1", Cell = "A1";
        public double Width = 40, Height = 40, X = 15, Y = 15;
        public bool KeepRatio = true;
        public PageAnchor Anchor = PageAnchor.BottomRight;
        private readonly Dictionary<string, Dictionary<int, PointF>> positions =
            new Dictionary<string, Dictionary<int, PointF>>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> ranges = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public static double InPoints(double mm) { return mm * 72 / 25.4; }

        public static bool ValidCell(string address)
        {
            return Regex.IsMatch(address ?? "", @"^[A-Z]{1,3}[1-9][0-9]{0,6}$");
        }

        public StampSettings Copy()
        {
            var copy = new StampSettings
            {
                ImagePath = ImagePath, Targets = Targets, Cell = Cell, Width = Width, Height = Height,
                X = X, Y = Y, KeepRatio = KeepRatio, Anchor = Anchor
            };
            foreach (var file in positions)
                copy.positions.Add(file.Key, new Dictionary<int, PointF>(file.Value));
            foreach (var file in ranges)
                copy.ranges.Add(file.Key, file.Value);
            return copy;
        }

        public string TargetsFor(string source)
        {
            string value;
            return source != null && ranges.TryGetValue(source, out value) ? value : Targets;
        }

        public void SetTargets(string source, string value)
        {
            if (source == null)
                Targets = value;
            else
                ranges[source] = value;
        }

        public bool TryPosition(string source, int index, out PointF value)
        {
            Dictionary<int, PointF> pages;
            value = PointF.Empty;
            return source != null && positions.TryGetValue(source, out pages) && pages.TryGetValue(index, out value);
        }

        public void SetPosition(string source, int index, PointF value)
        {
            Dictionary<int, PointF> pages;
            if (!positions.TryGetValue(source, out pages))
            {
                pages = new Dictionary<int, PointF>();
                positions.Add(source, pages);
            }
            pages[index] = value;
        }

        public void ResetPosition(string source, int index)
        {
            Dictionary<int, PointF> pages;
            if (source != null && positions.TryGetValue(source, out pages))
                pages.Remove(index);
        }

        public RectangleF OnPage(double pageWidth, double pageHeight, int page, string source = null)
        {
            double width = InPoints(Width), height = InPoints(Height);
            double x = InPoints(X), y = InPoints(Y);
            PointF fixedPosition;
            if (TryPosition(source, page, out fixedPosition))
            {
                x = fixedPosition.X;
                y = fixedPosition.Y;
            }
            else
            {
                if (Anchor == PageAnchor.TopRight || Anchor == PageAnchor.BottomRight)
                    x = pageWidth - width - x;
                if (Anchor == PageAnchor.BottomLeft || Anchor == PageAnchor.BottomRight)
                    y = pageHeight - height - y;
            }
            if (x < -0.01 || y < -0.01 || x + width > pageWidth + 0.01 || y + height > pageHeight + 0.01)
                throw new InvalidOperationException("第 " + page + " 页的公章超出页面。请调整尺寸或边距。");
            return new RectangleF((float)Math.Max(0, x), (float)Math.Max(0, y), (float)width, (float)height);
        }

        public int[] Selected(int count, string unit, string source = null)
        {
            return PageSelection.Parse(TargetsFor(source), count, unit, true)
                .SelectMany(range => Enumerable.Range(range.Item1, range.Item2 - range.Item1 + 1))
                .Distinct().OrderBy(item => item).ToArray();
        }
    }

    internal static class PageSelection
    {
        private static readonly Regex Syntax = new Regex(@"^([0-9]+)\s*(?:-\s*([0-9]+))?$");

        public static List<Tuple<int, int>> Parse(string text, int count, string unit, bool allowAll)
        {
            if (count < 1)
                throw new InvalidDataException("该文件没有可处理的" + unit + "。");
            if (String.IsNullOrWhiteSpace(text))
                return Enumerable.Range(1, count).Select(item => Tuple.Create(item, item)).ToList();
            if (allowAll && (text.Trim() == "全部" || text.Trim() == "*"))
                return new List<Tuple<int, int>> { Tuple.Create(1, count) };

            var ranges = new List<Tuple<int, int>>();
            string normalized = text.Replace('，', ',').Replace('、', ',').Replace('–', '-').Replace('－', '-');
            foreach (string part in normalized.Split(','))
            {
                Match match = Syntax.Match(part.Trim());
                int first, last;
                if (!match.Success || !Int32.TryParse(match.Groups[1].Value, out first) ||
                    first < 1 || first > count)
                    throw new ArgumentException(unit + "编号无效。范围为 1 至 " + count + "，例如 1,3-5。");
                last = first;
                if (match.Groups[2].Success && (!Int32.TryParse(match.Groups[2].Value, out last) ||
                    last < first || last > count))
                    throw new ArgumentException(unit + "范围无效。范围为 1 至 " + count + "。");
                ranges.Add(Tuple.Create(first, last));
            }
            return ranges;
        }
    }

    internal static class StampImage
    {
        public static Bitmap Load(string path, int minWidth, bool trim)
        {
            Bitmap bitmap = null;
            try
            {
                using (Image input = Image.FromFile(path))
                {
                    if (input.RawFormat.Guid != ImageFormat.Png.Guid && input.RawFormat.Guid != ImageFormat.Jpeg.Guid)
                        throw new ArgumentException("请选择 PNG 或 JPG 图片。");
                    if (input.Width < minWidth || (long)input.Width * input.Height > 24000000)
                        throw new ArgumentException("图片宽度至少需要 " + minWidth + " 像素，总像素数最多 2400 万。");

                    bitmap = new Bitmap(input.Width, input.Height, PixelFormat.Format32bppArgb);
                    using (Graphics graphics = Graphics.FromImage(bitmap))
                    {
                        graphics.CompositingMode = System.Drawing.Drawing2D.CompositingMode.SourceCopy;
                        // Copy the pixel bounds without letting the embedded DPI scale the image.
                        var pixels = new Rectangle(0, 0, input.Width, input.Height);
                        graphics.DrawImage(input, pixels, pixels, GraphicsUnit.Pixel);
                    }
                }
                if (!trim)
                    return bitmap;
                Rectangle bounds = VisibleBounds(bitmap);
                if (bounds.Width < 1 || bounds.Height < 1)
                    throw new ArgumentException("印章图片完全透明。");
                var cropped = bitmap.Clone(bounds, PixelFormat.Format32bppArgb);
                bitmap.Dispose();
                return cropped;
            }
            catch (Exception error)
            {
                if (bitmap != null)
                    bitmap.Dispose();
                string detail = error is ArgumentException ? "\n" + error.Message : "";
                throw new InvalidOperationException("无法读取印章图片，请重新选择 PNG 或 JPG。" + detail, error);
            }
        }

        private static Rectangle VisibleBounds(Bitmap image)
        {
            var area = new Rectangle(0, 0, image.Width, image.Height);
            BitmapData data = image.LockBits(area, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            int firstX = image.Width, firstY = image.Height, lastX = -1, lastY = -1;
            try
            {
                var row = new byte[image.Width * 4];
                for (int y = 0; y < image.Height; y++)
                {
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), row, 0, row.Length);
                    for (int x = 0; x < image.Width; x++)
                    {
                        if (row[x * 4 + 3] == 0)
                            continue;
                        firstX = Math.Min(firstX, x);
                        lastX = Math.Max(lastX, x);
                        firstY = Math.Min(firstY, y);
                        lastY = y;
                    }
                }
            }
            finally { image.UnlockBits(data); }
            return lastX < 0 ? Rectangle.Empty : Rectangle.FromLTRB(firstX, firstY, lastX + 1, lastY + 1);
        }
    }

    internal sealed class DocumentStamp : IDisposable
    {
        private readonly Bitmap image;
        private string temporaryImage;
        public readonly StampSettings Settings;

        public DocumentStamp(StampSettings settings)
        {
            if (settings == null || String.IsNullOrWhiteSpace(settings.ImagePath))
                throw new ArgumentException("请先选择印章图片。");
            Settings = settings;
            image = StampImage.Load(settings.ImagePath, 1, true);
        }

        public string OfficeImage()
        {
            if (temporaryImage == null)
            {
                temporaryImage = Path.Combine(Path.GetTempPath(), "PdfToolbox-Stamp-" + Guid.NewGuid().ToString("N") + ".png");
                image.Save(temporaryImage, ImageFormat.Png);
            }
            return temporaryImage;
        }

        public int ApplyPdf(string source, string destination, string placementSource = null)
        {
            string settingsKey = placementSource ?? source;
            using (PdfDocument document = PdfReader.Open(source, PdfDocumentOpenMode.Modify))
            using (var bytes = new MemoryStream())
            {
                int[] pages = Settings.Selected(document.PageCount, "页面", settingsKey);
                image.Save(bytes, ImageFormat.Png);
                bytes.Position = 0;
                using (var picture = XImage.FromStream(bytes))
                {
                    foreach (int number in pages)
                    {
                        PdfPage page = document.Pages[number - 1];
                        var geometry = new PdfSeal.PageGeometry(page);
                        RectangleF bounds = Settings.OnPage(geometry.Width, geometry.Height, number, settingsKey);
                        using (XGraphics graphics = XGraphics.FromPdfPage(page, XGraphicsPdfPageOptions.Append))
                        {
                            graphics.MultiplyTransform(geometry.DisplayTransform);
                            graphics.DrawImage(picture, bounds.X, bounds.Y, bounds.Width, bounds.Height);
                        }
                    }
                    document.Save(destination);
                }
                return pages.Length;
            }
        }

        public void Dispose()
        {
            image.Dispose();
            if (temporaryImage != null)
                OutputFiles.RemoveFile(temporaryImage);
        }
    }
}
