using System;
using System.Drawing;
using System.IO;

namespace ExcelToPdf
{
    internal sealed class SheetPreviewMap
    {
        private readonly double scaleX, scaleY, offsetX, offsetY;
        public readonly RectangleF WorksheetBounds;

        public SheetPreviewMap(RectangleF bounds, PointF first, PointF second, PointF printedFirst, PointF printedSecond)
        {
            WorksheetBounds = bounds;
            scaleX = (printedSecond.X - printedFirst.X) / (second.X - first.X);
            scaleY = (printedSecond.Y - printedFirst.Y) / (second.Y - first.Y);
            if (!(scaleX > 0.02 && scaleX < 5 && scaleY > 0.02 && scaleY < 5))
                throw new InvalidDataException("无法计算工作表预览比例。可选择更小的预览范围重试。");
            offsetX = printedFirst.X - first.X * scaleX;
            offsetY = printedFirst.Y - first.Y * scaleY;
        }

        private SheetPreviewMap(SheetPreviewMap source, double x, double y)
        {
            WorksheetBounds = source.WorksheetBounds;
            scaleX = source.scaleX;
            scaleY = source.scaleY;
            offsetX = source.offsetX - x;
            offsetY = source.offsetY - y;
        }

        public SheetPreviewMap Cropped(double x, double y) { return new SheetPreviewMap(this, x, y); }

        public RectangleF ToPage(RectangleF box)
        {
            return new RectangleF((float)(offsetX + box.X * scaleX), (float)(offsetY + box.Y * scaleY),
                (float)(box.Width * scaleX), (float)(box.Height * scaleY));
        }

        public PointF ToSheet(PointF point)
        {
            return new PointF((float)((point.X - offsetX) / scaleX), (float)((point.Y - offsetY) / scaleY));
        }
    }

    internal sealed class StampPreview : IDisposable
    {
        public readonly Bitmap Image;
        public readonly SizeF Size;
        public readonly int Count, Index;
        public readonly string Name;
        public readonly SheetPreviewMap Sheet;
        public readonly PointF ExcelOrigin;
        public readonly string PlacementError;

        public StampPreview(Bitmap image, SizeF size, int count, int index, string name,
            SheetPreviewMap sheet = null, PointF excelOrigin = default(PointF), string placementError = null)
        {
            Image = image;
            Size = size;
            Count = count;
            Index = index;
            Name = name;
            Sheet = sheet;
            ExcelOrigin = excelOrigin;
            PlacementError = placementError;
        }

        public static StampPreview RenderSheet(Pdfium.Page page, int count, int index, string name,
            SheetPreviewMap map, PointF excelOrigin)
        {
            RectangleF bounds = map.ToPage(map.WorksheetBounds);
            bounds.Inflate(9, 9);
            bounds.Intersect(new RectangleF(0, 0, (float)page.Width, (float)page.Height));
            if (bounds.Width < 2 || bounds.Height < 2)
                throw new InvalidDataException("工作表定位范围超出预览。请调整预览范围后重试。");
            using (Bitmap pageImage = page.Render(150, 2400))
            {
                double xScale = pageImage.Width / page.Width;
                double yScale = pageImage.Height / page.Height;
                var pixels = Rectangle.FromLTRB((int)Math.Floor(bounds.Left * xScale),
                    (int)Math.Floor(bounds.Top * yScale), Math.Min(pageImage.Width, (int)Math.Ceiling(bounds.Right * xScale)),
                    Math.Min(pageImage.Height, (int)Math.Ceiling(bounds.Bottom * yScale)));
                Bitmap image = pageImage.Clone(pixels, pageImage.PixelFormat);
                return new StampPreview(image, new SizeF((float)(pixels.Width / xScale), (float)(pixels.Height / yScale)),
                    count, index, name, map.Cropped(pixels.Left / xScale, pixels.Top / yScale), excelOrigin);
            }
        }

        public static StampPreview Load(string source, int index, string excelRange, string anchorCell, bool previewPdf)
        {
            if (!File.Exists(source))
                throw new FileNotFoundException("找不到源文件。请确认文件仍在原位置。");
            if (Toolbox.Supports(source, Operation.Split))
                return OpenPdf(source, index);

            string directory = Path.Combine(Path.GetTempPath(), "PdfToolbox-Preview-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try
            {
                string pdf = Path.Combine(directory, "preview.pdf");
                if (ExcelPdf.Supports(source))
                {
                    using (var excel = new ExcelPdf())
                    {
                        if (!previewPdf)
                            return excel.PreviewSheet(source, index, excelRange, anchorCell, directory);
                        excel.Export(source, pdf);
                    }
                }
                else if (WordPdf.Supports(source))
                {
                    using (var word = new WordPdf())
                        word.Export(source, pdf);
                }
                else
                    Toolbox.PictureToPdf(source, pdf);
                return OpenPdf(pdf, index);
            }
            finally { OutputFiles.RemoveFolder(directory); }
        }

        private static StampPreview OpenPdf(string path, int index)
        {
            using (var pdf = new Pdfium.Document(path))
            {
                if (pdf.Count == 0)
                    throw new InvalidDataException("这个文件没有可预览的页面。");
                index = Math.Max(1, Math.Min(index, pdf.Count));
                using (Pdfium.Page page = pdf.OpenPage(index - 1))
                    return new StampPreview(page.Render(144, 2300), new SizeF((float)page.Width, (float)page.Height),
                        pdf.Count, index, "第 " + index + " 页");
            }
        }

        public void Dispose() { Image.Dispose(); }
    }
}
