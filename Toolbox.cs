using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace ExcelToPdf
{
    internal enum Operation { ToPdf, Split, Merge, ToImages, ToExcel, ToWord }

    internal sealed class JobOptions
    {
        public Operation Mode;
        public string Destination, Ranges, SealPath;
        public double SealSize;
        public int Dpi;
        public bool Jpeg, Ocr, OriginalPages, KeepStampFormat;
        public StampSettings Stamp;
    }

    internal sealed class JobResult
    {
        public readonly string Path, Status, Details;
        public JobResult(string path, string status, string details = null)
        {
            Path = path;
            Status = status;
            Details = details;
        }
    }

    internal sealed class Toolbox : IDisposable
    {
        private readonly JobOptions options;
        private readonly PdfSeal seal;
        private readonly DocumentStamp stamp;
        private ExcelPdf excel;
        private WordPdf word;

        public Toolbox(JobOptions options)
        {
            this.options = options;
            try
            {
                if (options.Mode == Operation.ToPdf && options.Stamp != null)
                    stamp = new DocumentStamp(options.Stamp);
                else if (options.KeepStampFormat)
                    throw new ArgumentException("请先设置公章。");
                if (options.SealPath != null && !options.KeepStampFormat)
                    seal = new PdfSeal(options.SealPath, options.SealSize);
            }
            catch
            {
                if (stamp != null) stamp.Dispose();
                throw;
            }
        }

        public static bool Supports(string path, Operation mode)
        {
            bool pdf = Path.GetExtension(path).Equals(".pdf", StringComparison.OrdinalIgnoreCase);
            if (mode == Operation.ToPdf)
                return SupportsNativeStamp(path) || IsPicture(path);
            return pdf;
        }

        public static bool SupportsNativeStamp(string path)
        {
            return Supports(path, Operation.Merge) || ExcelPdf.Supports(path) || WordPdf.Supports(path);
        }

        private static bool IsPicture(string path)
        {
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".png":
                case ".jpg":
                case ".jpeg":
                case ".bmp":
                case ".tif":
                case ".tiff":
                    return true;
                default:
                    return false;
            }
        }

        public JobResult Process(string[] sources)
        {
            foreach (string source in sources)
                if (!File.Exists(source))
                    throw new FileNotFoundException("找不到原文件。请确认文件仍在原位置。", source);
            string directory = options.Destination ?? Path.GetDirectoryName(sources[0]);
            if (!Directory.Exists(directory))
                throw new DirectoryNotFoundException("找不到保存文件夹，请重新选择。");
            string name = Path.GetFileNameWithoutExtension(sources[0]);
            switch (options.Mode)
            {
                case Operation.ToPdf:
                    if (options.KeepStampFormat)
                        return StampDocument(sources[0], directory, name);
                    if (Supports(sources[0], Operation.Merge) && stamp == null && seal == null)
                        throw new InvalidOperationException("此文件已经是 PDF。可勾选添加公章或添加骑缝章。");
                    return CreatePdf(directory, name, path => ExportInput(sources[0], path), sources[0]);
                case Operation.Merge:
                    if (sources.Length < 2)
                        throw new InvalidOperationException("请选择至少两个 PDF 文件。");
                    return CreatePdf(directory, name + "（合并）", path => Merge(sources, path));
                case Operation.Split:
                    return ExportFolder(directory, name + "（拆分）", folder => Split(sources[0], folder));
                case Operation.ToImages:
                    return ExportFolder(directory, name + "（图片）", folder => ExportImages(sources[0], folder));
                case Operation.ToExcel:
                case Operation.ToWord:
                    return ExportOffice(sources[0], directory, name);
                default:
                    throw new InvalidOperationException("请选择处理方式。");
            }
        }

        private JobResult StampDocument(string source, string directory, string name)
        {
            if (!SupportsNativeStamp(source))
                throw new InvalidOperationException("图片可转换为 PDF 后加盖公章。");
            string extension = Path.GetExtension(source);
            string temporary = TemporaryFile(directory, extension);
            try
            {
                int count;
                if (ExcelPdf.Supports(source) || WordPdf.Supports(source))
                {
                    File.Copy(source, temporary);
                    File.SetAttributes(temporary, File.GetAttributes(temporary) & ~FileAttributes.ReadOnly);
                    if (ExcelPdf.Supports(source))
                    {
                        if (excel == null)
                            excel = new ExcelPdf();
                        count = excel.AddStamp(temporary, stamp, source);
                    }
                    else
                    {
                        if (word == null)
                            word = new WordPdf();
                        count = word.AddStamp(temporary, stamp, source);
                    }
                }
                else
                    count = stamp.ApplyPdf(source, temporary);

                return new JobResult(OutputFiles.Publish(temporary, directory, name + "（公章）", extension),
                    "已盖章", "已添加 " + count + " 枚公章。");
            }
            finally { OutputFiles.RemoveFile(temporary); }
        }

        private void ExportInput(string source, string destination)
        {
            if (ExcelPdf.Supports(source))
            {
                if (excel == null)
                    excel = new ExcelPdf();
                excel.Export(source, destination);
            }
            else if (WordPdf.Supports(source))
            {
                if (word == null)
                    word = new WordPdf();
                word.Export(source, destination);
            }
            else if (Supports(source, Operation.Merge))
                File.Copy(source, destination);
            else
                PictureToPdf(source, destination);
        }

        private JobResult CreatePdf(string directory, string name, Action<string> write, string placementSource = null)
        {
            string temporary = TemporaryFile(directory, ".pdf");
            string fullStamp = null, edgeStamp = null;
            try
            {
                write(temporary);
                using (FileStream source = File.OpenRead(temporary))
                    if (source.ReadByte() != '%' || source.ReadByte() != 'P' || source.ReadByte() != 'D' ||
                        source.ReadByte() != 'F' || source.ReadByte() != '-')
                        throw new InvalidDataException("未生成有效的 PDF 文件。");
                string output = temporary;
                int stampCount = 0;
                if (stamp != null && placementSource != null)
                {
                    fullStamp = TemporaryFile(directory, ".pdf");
                    stampCount = stamp.ApplyPdf(output, fullStamp, placementSource);
                    output = fullStamp;
                    name += "（公章）";
                }
                bool edgeApplied = false;
                if (seal != null)
                {
                    edgeStamp = TemporaryFile(directory, ".pdf");
                    edgeApplied = seal.Apply(output, edgeStamp);
                    if (edgeApplied)
                    {
                        output = edgeStamp;
                        name += "（骑缝章）";
                    }
                }
                string status = stampCount > 0 ? (edgeApplied ? "已盖两种章" : "已盖公章") :
                    (edgeApplied ? "已盖骑缝章" : seal == null ? "已完成" : "已完成（单页）");
                string detail = stampCount > 0 ? "已添加 " + stampCount + " 枚公章。" : null;
                if (seal != null && !edgeApplied)
                    detail += "单页 PDF 不加骑缝章。";
                return new JobResult(OutputFiles.Publish(output, directory, name, ".pdf"), status, detail);
            }
            finally
            {
                OutputFiles.RemoveFile(temporary);
                if (fullStamp != null)
                    OutputFiles.RemoveFile(fullStamp);
                if (edgeStamp != null)
                    OutputFiles.RemoveFile(edgeStamp);
            }
        }

        internal static void PictureToPdf(string source, string destination)
        {
            using (Image picture = Image.FromFile(source))
            using (var pdf = new PdfDocument())
            {
                var dimension = new FrameDimension(picture.FrameDimensionsList[0]);
                int frames = picture.GetFrameCount(dimension);
                for (int index = 0; index < frames; index++)
                {
                    picture.SelectActiveFrame(dimension, index);
                    using (var frame = new Bitmap(picture))
                    using (var imageBytes = new MemoryStream())
                    {
                        OrientPicture(picture, frame);
                        frame.Save(imageBytes, ImageFormat.Png);
                        imageBytes.Position = 0;
                        using (XImage rendered = XImage.FromStream(imageBytes))
                        {
                            PdfPage page = pdf.AddPage();
                            page.Size = PdfSharp.PageSize.A4;
                            if (frame.Width > frame.Height)
                                page.Orientation = PdfSharp.PageOrientation.Landscape;
                            double scale = Math.Min((page.Width.Point - 68) / frame.Width,
                                (page.Height.Point - 68) / frame.Height);
                            double width = frame.Width * scale, height = frame.Height * scale;
                            using (XGraphics graphics = XGraphics.FromPdfPage(page))
                                graphics.DrawImage(rendered, (page.Width.Point - width) / 2,
                                    (page.Height.Point - height) / 2, width, height);
                        }
                    }
                }
                pdf.Save(destination);
            }
        }

        private static void OrientPicture(Image original, Bitmap frame)
        {
            if (Array.IndexOf(original.PropertyIdList, 0x0112) < 0)
                return;
            byte[] value = original.GetPropertyItem(0x0112).Value;
            int orientation = value[0];
            var transforms = new[] { RotateFlipType.RotateNoneFlipNone, RotateFlipType.RotateNoneFlipX,
                RotateFlipType.Rotate180FlipNone, RotateFlipType.Rotate180FlipX, RotateFlipType.Rotate90FlipX,
                RotateFlipType.Rotate90FlipNone, RotateFlipType.Rotate270FlipX, RotateFlipType.Rotate270FlipNone };
            if (orientation >= 1 && orientation <= transforms.Length)
                frame.RotateFlip(transforms[orientation - 1]);
        }

        private static void Merge(IEnumerable<string> sources, string destination)
        {
            using (var output = new PdfDocument())
            {
                foreach (string source in sources)
                using (var input = PdfReader.Open(source, PdfDocumentOpenMode.Import))
                    foreach (PdfPage page in input.Pages)
                        output.AddPage(page);
                output.Save(destination);
            }
        }

        private static JobResult ExportFolder(string directory, string name, Func<string, int> write)
        {
            string temporary = TemporaryFile(directory, ".tmp");
            Directory.CreateDirectory(temporary);
            try
            {
                int count = write(temporary);
                string destination = OutputFiles.Publish(temporary, directory, name, "");
                return new JobResult(destination, "已生成 " + count + " 个文件");
            }
            finally { OutputFiles.RemoveFolder(temporary); }
        }

        private int Split(string source, string directory)
        {
            using (var input = PdfReader.Open(source, PdfDocumentOpenMode.Import))
            {
                var ranges = PageSelection.Parse(options.Ranges, input.PageCount, "页面", false);
                for (int index = 0; index < ranges.Count; index++)
                {
                    int start = ranges[index].Item1, end = ranges[index].Item2;
                    using (var output = new PdfDocument())
                    {
                        for (int page = start; page <= end; page++)
                            output.AddPage(input.Pages[page - 1]);
                        string label = start == end ? start.ToString() : start + "-" + end;
                        output.Save(Path.Combine(directory, (index + 1).ToString("D3") + "-第" + label + "页.pdf"));
                    }
                }
                return ranges.Count;
            }
        }

        private int ExportImages(string source, string directory)
        {
            using (var document = new Pdfium.Document(source))
            {
                int count = document.Count;
                for (int index = 0; index < count; index++)
                using (Pdfium.Page page = document.OpenPage(index))
                using (Bitmap bitmap = page.Render(options.Dpi))
                {
                    string path = Path.Combine(directory, "第" + (index + 1).ToString("D4") +
                        "页" + (options.Jpeg ? ".jpg" : ".png"));
                    bitmap.Save(path, options.Jpeg ? ImageFormat.Jpeg : ImageFormat.Png);
                }
                return count;
            }
        }

        private JobResult ExportOffice(string source, string directory, string name)
        {
            string extension = options.Mode == Operation.ToWord ? ".docx" : ".xlsx";
            string temporary = TemporaryFile(directory, extension);
            try
            {
                bool asWord = options.Mode == Operation.ToWord;
                if (options.OriginalPages)
                {
                    OriginalPageOffice.SavePages(source, temporary, asWord);
                    return new JobResult(OutputFiles.Publish(temporary, directory, name + "（原页）", extension), "已保留原页");
                }
                int ocrPages;
                PdfGrid[] content = ReadPageGrids(source, out ocrPages);
                if (asWord)
                    LayoutOffice.SaveWord(temporary, content);
                else
                    LayoutOffice.SaveExcel(temporary, content);
                int emptyPages = content.Count(page => !page.HasText);
                string status = emptyPages > 0 ? emptyPages + " 页无文字" :
                    (ocrPages > 0 ? "已完成（OCR）" : "已完成");
                string details = emptyPages > 0 ? "有 " + emptyPages + " 页未提取到文字，已保留对应空页或空工作表。" : null;
                return new JobResult(OutputFiles.Publish(temporary, directory, name, extension), status, details);
            }
            finally { OutputFiles.RemoveFile(temporary); }
        }

        private PdfGrid[] ReadPageGrids(string source, out int ocrPages)
        {
            ocrPages = 0;
            using (var document = new Pdfium.Document(source))
            {
                var pages = new PdfGrid[document.Count];
                List<List<PdfMark>>[] recognized = null;
                for (int index = 0; index < pages.Length; index++)
                using (Pdfium.Page page = document.OpenPage(index))
                {
                    List<PdfMark> marks = page.ReadMarks();
                    if (marks.Count == 0 && options.Ocr)
                    {
                        if (recognized == null)
                            recognized = PdfContent.Read(source, true, out ocrPages);
                        double scale = Math.Min(220 / 72.0, 3100 / Math.Max(page.Width, page.Height));
                        marks = recognized[index].SelectMany(line => line).Select(mark => new PdfMark(mark.Text,
                            mark.Left / scale, mark.Right / scale, mark.Baseline / scale, mark.Height / scale)).ToList();
                    }
                    pages[index] = new PdfGrid(page.Width, page.Height, marks, page.ReadRules());
                }
                if (!pages.Any(page => page.HasText))
                    throw new InvalidDataException("没有可编辑文字。可启用 OCR，或选择保留原页图片。");
                return pages;
            }
        }

        private static string TemporaryFile(string directory, string extension)
        {
            return Path.Combine(directory, Guid.NewGuid().ToString("N") + extension);
        }

        public void Dispose()
        {
            try { if (excel != null) excel.Dispose(); }
            finally
            {
                try { if (word != null) word.Dispose(); }
                finally
                {
                    if (seal != null) seal.Dispose();
                    if (stamp != null) stamp.Dispose();
                }
            }
        }
    }
}
