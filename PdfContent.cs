using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text;
using System.Web.Script.Serialization;

namespace ExcelToPdf
{
    internal sealed class PdfMark
    {
        public readonly string Text;
        public readonly double Left, Right, Baseline, Height;
        public readonly double FontSize;
        public readonly bool Bold;
        public readonly int SourceIndex, PreviousIndex;
        public readonly bool LeadingSpace;

        public PdfMark(string text, double left, double right, double baseline, double height,
            double fontSize = 0, bool bold = false, int sourceIndex = -1, int previousIndex = -1,
            bool leadingSpace = false)
        {
            Text = text;
            Left = left;
            Right = right;
            Baseline = baseline;
            Height = height;
            FontSize = fontSize > 0 && fontSize < 144 ? fontSize : Math.Min(12, Math.Max(7, height));
            Bold = bold;
            SourceIndex = sourceIndex;
            PreviousIndex = previousIndex;
            LeadingSpace = leadingSpace;
        }
    }

    internal static class PdfContent
    {
        public static List<List<PdfMark>>[] Read(string source, bool useOcr, out int ocrPages)
        {
            ocrPages = 0;
            using (var document = new Pdfium.Document(source))
            {
                var pages = new List<List<PdfMark>>[document.Count];
                string scanDirectory = null;
                try
                {
                    for (int index = 0; index < pages.Length; index++)
                    using (Pdfium.Page page = document.OpenPage(index))
                    {
                        pages[index] = GroupLines(page.ReadMarks());
                        if (useOcr && pages[index].Count == 0)
                        {
                            if (scanDirectory == null)
                            {
                                scanDirectory = Path.Combine(Path.GetTempPath(), "PdfToolbox-OCR-" + Guid.NewGuid().ToString("N"));
                                Directory.CreateDirectory(scanDirectory);
                            }
                            using (var bitmap = page.Render(220, 3100))
                                bitmap.Save(Path.Combine(scanDirectory, index + ".png"), ImageFormat.Png);
                        }
                    }

                    if (scanDirectory != null)
                        ocrPages = ReadScans(scanDirectory, pages);
                }
                finally
                {
                    if (scanDirectory != null)
                        OutputFiles.RemoveFolder(scanDirectory);
                }
                if (!pages.Any(page => page.Count > 0))
                    throw new InvalidDataException("没有识别到可编辑文字。扫描件可勾选 OCR 并确认 Windows 已安装相应识别语言。");
                return pages;
            }
        }

        private static List<List<PdfMark>> GroupLines(List<PdfMark> marks)
        {
            var result = new List<List<PdfMark>>();
            var line = new List<PdfMark>();
            double baseline = 0, height = 0;
            foreach (PdfMark mark in marks.OrderBy(item => item.Baseline))
            {
                if (line.Count > 0 && Math.Abs(mark.Baseline - baseline) > Math.Max(1.8, 0.30 * Math.Max(mark.Height, height)))
                {
                    result.Add(GroupColumns(line));
                    line.Clear();
                }
                if (line.Count == 0)
                {
                    baseline = mark.Baseline;
                    height = mark.Height;
                }
                line.Add(mark);
            }
            if (line.Count > 0)
                result.Add(GroupColumns(line));
            return result;
        }

        private static List<PdfMark> GroupColumns(IEnumerable<PdfMark> line)
        {
            var result = new List<PdfMark>();
            var text = new StringBuilder();
            PdfMark first = null;
            PdfMark previous = null;
            foreach (PdfMark mark in line.OrderBy(item => item.Left))
            {
                if (previous == null)
                {
                    first = mark;
                }
                else
                {
                    double gap = mark.Left - previous.Right;
                    double size = Math.Max(mark.Height, previous.Height);
                    if (gap > Math.Max(8, size * 0.92))
                    {
                        result.Add(new PdfMark(text.ToString(), first.Left, previous.Right, first.Baseline, first.Height));
                        text.Clear();
                        first = mark;
                    }
                    else if (gap > Math.Max(1.65, size * 0.27) &&
                        !IsCjk(previous.Text[previous.Text.Length - 1]) && !IsCjk(mark.Text[0]))
                        text.Append(' ');
                }
                text.Append(mark.Text);
                previous = mark;
            }
            if (previous != null)
                result.Add(new PdfMark(text.ToString(), first.Left, previous.Right, first.Baseline, first.Height));
            return result;
        }

        private static bool IsCjk(char character)
        {
            return character >= 0x2e80 && character <= 0x9fff;
        }

        private static int ReadScans(string directory, List<List<PdfMark>>[] pages)
        {
            string command;
            using (var source = typeof(PdfContent).Assembly.GetManifestResourceStream("ExcelToPdf.RecognizePages.ps1"))
            using (var reader = new StreamReader(source))
                command = Convert.ToBase64String(Encoding.Unicode.GetBytes(reader.ReadToEnd()));
            var start = new ProcessStartInfo(
                Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
                "-NoLogo -NoProfile -NonInteractive -EncodedCommand " + command)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardError = true
            };
            start.EnvironmentVariables["PDF_TOOLBOX_OCR_DIRECTORY"] = directory;
            using (Process process = Process.Start(start))
            {
                // Read the errors asynchronously so the child cannot block on a full pipe.
                var errors = process.StandardError.ReadToEndAsync();
                if (!process.WaitForExit(180000))
                {
                    process.Kill();
                    throw new IOException("OCR 识别超时。可先拆分 PDF，再识别较小的文件。");
                }
                if (process.ExitCode != 0)
                {
                    if (errors.Result.Contains("NO_OCR_LANGUAGE"))
                        throw new InvalidOperationException("Windows 没有可用的 OCR 语言。请安装相应识别语言，或关闭 OCR 后重试。");
                    throw new InvalidOperationException("Windows OCR 未能完成。可关闭 OCR 后导出文件中已有的文字。");
                }
            }

            int recognized = 0;
            var json = new JavaScriptSerializer { MaxJsonLength = 24000000 };
            for (int index = 0; index < pages.Length; index++)
            {
                string result = Path.Combine(directory, index + ".json");
                if (!File.Exists(result))
                    continue;
                ScanWord[][] words = json.Deserialize<ScanWord[][]>(File.ReadAllText(result));
                pages[index] = GroupLines(words.SelectMany(line => line)
                    .Where(word => !String.IsNullOrWhiteSpace(word.Text))
                    .Select(word => new PdfMark(word.Text, word.X, word.X + word.Width,
                        word.Y + word.Height, word.Height)).ToList());
                if (pages[index].Count > 0)
                    recognized++;
            }
            return recognized;
        }

        public sealed class ScanWord
        {
            public string Text { get; set; }
            public double X { get; set; }
            public double Y { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
        }
    }
}
