using System;
using System.IO;
using System.Runtime.InteropServices;

namespace ExcelToPdf
{
    internal sealed class WordPdf : IDisposable
    {
        private readonly dynamic application;
        private readonly dynamic documents;

        public WordPdf()
        {
            Exception lastError = null;
            foreach (string id in new[] { "Word.Application", "KWPS.Application" })
            {
                dynamic candidate = null;
                try
                {
                    Type type = Type.GetTypeFromProgID(id);
                    if (type == null)
                        continue;
                    candidate = Activator.CreateInstance(type);
                    candidate.DisplayAlerts = 0;
                    candidate.AutomationSecurity = 3;
                    documents = candidate.Documents;
                    application = candidate;
                    return;
                }
                catch (Exception error)
                {
                    lastError = error;
                    Quit((object)candidate);
                }
            }

            throw new InvalidOperationException("无法启动 Word 或 WPS 文字，请确认已安装并能正常打开。", lastError);
        }

        public static bool Supports(string path)
        {
            string extension = Path.GetExtension(path).ToLowerInvariant();
            return (extension == ".docx" || extension == ".doc" || extension == ".docm") &&
                !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);
        }

        public void Export(string path, string destination)
        {
            dynamic document = Open(path, true);
            try
            {
                document.ExportAsFixedFormat(destination, 17);
            }
            finally { Close((object)document); }
        }

        public int AddStamp(string path, DocumentStamp stamp, string source)
        {
            dynamic document = Open(path, false);
            try
            {
                if ((bool)document.ReadOnly)
                    throw new InvalidOperationException("这份 Word 文档以只读方式打开，无法添加公章。");

                document.Repaginate();
                int pageCount = (int)document.ComputeStatistics(2); // wdStatisticPages
                int[] selected = stamp.Settings.Selected(pageCount, "页面", source);
                string image = stamp.OfficeImage();
                foreach (int number in selected)
                {
                    dynamic anchor = FindPageAnchor((object)document, number, pageCount);
                    dynamic section = anchor.Sections.Item(1);
                    dynamic setup = section.PageSetup;
                    dynamic shape = null;
                    try
                    {
                        var rectangle = stamp.Settings.OnPage((double)setup.PageWidth, (double)setup.PageHeight, number, source);
                        shape = document.Shapes.AddPicture(image, false, true, rectangle.X, rectangle.Y,
                            rectangle.Width, rectangle.Height, anchor);
                        shape.WrapFormat.Type = 3; // wdWrapFront
                        shape.RelativeHorizontalPosition = 1; // Page
                        shape.RelativeVerticalPosition = 1; // Page
                        shape.LayoutInCell = 0;
                        shape.Left = rectangle.X;
                        shape.Top = rectangle.Y;
                        shape.LockAnchor = true;
                        if ((int)shape.Anchor.Information[3] != number)
                            throw new InvalidOperationException("Word 无法把公章固定在第 " + number + " 页，请调整该页的段落或先转换为 PDF。");
                    }
                    finally
                    {
                        Release((object)shape);
                        Release((object)setup);
                        Release((object)section);
                        Release((object)anchor);
                    }
                }
                document.Save();
                return selected.Length;
            }
            finally { Close((object)document); }
        }

        private static object FindPageAnchor(object wordDocument, int number, int pageCount)
        {
            dynamic document = wordDocument;
            dynamic pageStart = document.GoTo(1, 1, number); // wdGoToPage, wdGoToAbsolute
            dynamic pageEnd = number < pageCount ? document.GoTo(1, 1, number + 1) : document.Content;
            int start = (int)pageStart.Start;
            int end = (int)(number < pageCount ? pageEnd.Start : pageEnd.End);
            Release((object)pageStart);
            Release((object)pageEnd);

            dynamic range = document.Range(start, Math.Max(start, end));
            dynamic paragraphs = range.Paragraphs;
            try
            {
                int count = (int)paragraphs.Count;
                for (int index = 1; index <= count; index++)
                {
                    dynamic paragraph = paragraphs.Item(index);
                    dynamic content = paragraph.Range;
                    int position = (int)content.Start;
                    Release((object)content);
                    Release((object)paragraph);
                    if (position >= end && end > start)
                        break;

                    dynamic anchor = document.Range(position, position);
                    if ((int)anchor.Information[3] == number) // Physical page number
                        return anchor;
                    Release((object)anchor);
                }
            }
            finally
            {
                Release((object)paragraphs);
                Release((object)range);
            }
            throw new InvalidOperationException("第 " + number + " 页没有可固定公章的段落。可先转换为 PDF 后添加。");
        }

        private object Open(string path, bool readOnly)
        {
            return documents.Open(path, false, readOnly, false, "", "", Type.Missing, "", "",
                Type.Missing, Type.Missing, false);
        }

        private static void Close(object value)
        {
            if (value == null)
                return;
            try { ((dynamic)value).Close(0); }
            catch (COMException) { }
            finally { Release(value); }
        }

        public void Dispose()
        {
            Release((object)documents);
            Quit((object)application);
        }

        private static void Quit(object engine)
        {
            if (engine == null)
                return;
            try { ((dynamic)engine).Quit(0); }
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
