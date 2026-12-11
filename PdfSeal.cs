using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace ExcelToPdf
{
    internal sealed class PdfSeal : IDisposable
    {
        private const int MaximumPagesPerSeal = 10;
        private readonly Bitmap image;
        private readonly double sizeInPoints;

        public PdfSeal(string imagePath, double sizeInMillimeters)
        {
            sizeInPoints = sizeInMillimeters * 72 / 25.4;
            image = StampImage.Load(imagePath, MaximumPagesPerSeal, false);
        }

        public bool Apply(string originalPdf, string stampedPdf)
        {
            using (PdfDocument document = PdfReader.Open(originalPdf, PdfDocumentOpenMode.Modify))
            {
                int pageCount = document.PageCount;
                if (pageCount < 2)
                    return false;

                // Balance the groups so a final page never has to form a seal on its own.
                int groups = (pageCount + MaximumPagesPerSeal - 1) / MaximumPagesPerSeal;
                int firstPage = 0;
                for (int remaining = groups; remaining > 0; remaining--)
                {
                    int groupSize = (pageCount - firstPage + remaining - 1) / remaining;
                    ApplyGroup(document, firstPage, groupSize);
                    firstPage += groupSize;
                }

                document.Save(stampedPdf);
                return true;
            }
        }

        private void ApplyGroup(PdfDocument document, int firstPage, int groupSize)
        {
            var pages = new PageGeometry[groupSize];
            double shortestHeight = double.MaxValue;
            double narrowestWidth = double.MaxValue;
            for (int i = 0; i < groupSize; i++)
            {
                pages[i] = new PageGeometry(document.Pages[firstPage + i]);
                shortestHeight = Math.Min(shortestHeight, pages[i].Height);
                narrowestWidth = Math.Min(narrowestWidth, pages[i].Width);
            }

            double scale = Math.Min(sizeInPoints / Math.Max(image.Width, image.Height),
                Math.Min(narrowestWidth / image.Width, shortestHeight / image.Height));
            double height = image.Height * scale;
            double top = (shortestHeight - height) / 2;
            for (int i = 0; i < groupSize; i++)
            {
                int start = image.Width * i / groupSize;
                int end = image.Width * (i + 1) / groupSize;
                double width = (end - start) * scale;
                using (var slice = image.Clone(new Rectangle(start, 0, end - start, image.Height),
                    PixelFormat.Format32bppArgb))
                using (var stream = new MemoryStream())
                {
                    slice.Save(stream, ImageFormat.Png);
                    stream.Position = 0;
                    using (var picture = XImage.FromStream(stream))
                    using (var graphics = XGraphics.FromPdfPage(document.Pages[firstPage + i],
                        XGraphicsPdfPageOptions.Append))
                    {
                        graphics.MultiplyTransform(pages[i].DisplayTransform);
                        graphics.DrawImage(picture, pages[i].Width - width, top, width, height);
                    }
                }
            }
        }

        public void Dispose()
        {
            image.Dispose();
        }

        internal sealed class PageGeometry
        {
            public readonly double Width;
            public readonly double Height;
            public readonly XMatrix DisplayTransform;

            public PageGeometry(PdfPage page)
            {
                PdfRectangle crop = page.CropBox;
                PdfRectangle media = page.MediaBox;
                if (crop.Width <= 0 || crop.Height <= 0)
                    crop = media;

                double left = Math.Max(crop.X1, media.X1);
                double top = page.Height.Point - Math.Min(crop.Y2, media.Y2);
                double width = Math.Min(crop.X2, media.X2) - left;
                double height = page.Height.Point - Math.Max(crop.Y1, media.Y1) - top;
                int rotation = (page.Rotate % 360 + 360) % 360;
                Width = rotation == 90 || rotation == 270 ? height : width;
                Height = rotation == 90 || rotation == 270 ? width : height;
                if (Width <= 0 || Height <= 0)
                    throw new InvalidDataException("PDF 页面尺寸无效，无法定位印章。");

                switch (rotation)
                {
                    case 90:
                        DisplayTransform = new XMatrix(0, -1, 1, 0, left, top + height);
                        break;
                    case 180:
                        DisplayTransform = new XMatrix(-1, 0, 0, -1, left + width, top + height);
                        break;
                    case 270:
                        DisplayTransform = new XMatrix(0, 1, -1, 0, left + width, top);
                        break;
                    default:
                        DisplayTransform = new XMatrix(1, 0, 0, 1, left, top);
                        break;
                }
            }
        }
    }
}
