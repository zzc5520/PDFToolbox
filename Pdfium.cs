using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace ExcelToPdf
{
    internal sealed class Pdfium
    {
        private static readonly object Gate = new object();
        private static IntPtr module;

        public static void Initialize()
        {
            lock (Gate)
            {
                if (module != IntPtr.Zero)
                    return;

                string directory = Path.Combine(Path.GetTempPath(), "PdfToolbox-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(directory);
                string file = Path.Combine(directory, "pdfium.dll");
                try
                {
                    using (Stream library = typeof(Pdfium).Assembly.GetManifestResourceStream("ExcelToPdf.Native.pdfium.dll"))
                    using (FileStream target = new FileStream(file, FileMode.CreateNew))
                        library.CopyTo(target);
                    // Use only the known library path and Windows system dependencies.
                    module = LoadLibraryEx(file, IntPtr.Zero, 0x00000100 | 0x00000800);
                    if (module == IntPtr.Zero)
                        throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                    FPDF_InitLibrary();
                    AppDomain.CurrentDomain.ProcessExit += delegate
                    {
                        FPDF_DestroyLibrary();
                        FreeLibrary(module);
                        RemoveLibrary(file, directory);
                    };
                }
                catch
                {
                    if (module != IntPtr.Zero)
                    {
                        FreeLibrary(module);
                        module = IntPtr.Zero;
                    }
                    RemoveLibrary(file, directory);
                    throw;
                }
            }
        }

        private static void RemoveLibrary(string path, string directory)
        {
            try
            {
                File.Delete(path);
                Directory.Delete(directory);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal sealed class Document : IDisposable
        {
            private readonly FileStream input;
            private readonly BlockReader reader;
            private readonly byte[] buffer = new byte[65536];
            private IntPtr handle;

            public Document(string path)
            {
                Initialize();
                input = File.OpenRead(path);
                try
                {
                    if (input.Length > UInt32.MaxValue)
                        throw new IOException("PDF 大于 4 GB，无法读取。");

                    reader = ReadBlock;
                    var access = new FileAccess
                    {
                        Length = (uint)input.Length,
                        Read = Marshal.GetFunctionPointerForDelegate(reader)
                    };
                    handle = FPDF_LoadCustomDocument(ref access, null);
                    if (handle == IntPtr.Zero)
                        throw new InvalidDataException(FPDF_GetLastError() == 4 ?
                            "PDF 需要打开密码。请使用已解锁的副本。" : "无法读取 PDF，请检查文件是否完整。");
                }
                catch
                {
                    input.Dispose();
                    throw;
                }
            }

            private int ReadBlock(IntPtr parameter, uint position, IntPtr destination, uint length)
            {
                try
                {
                    input.Position = position;
                    uint copied = 0;
                    while (copied < length)
                    {
                        int count = input.Read(buffer, 0, (int)Math.Min((uint)buffer.Length, length - copied));
                        if (count == 0)
                            return 0;
                        Marshal.Copy(buffer, 0, new IntPtr(destination.ToInt64() + copied), count);
                        copied += (uint)count;
                    }
                    return 1;
                }
                catch (IOException) { return 0; }
            }

            public int Count { get { return FPDF_GetPageCount(handle); } }

            public Page OpenPage(int number)
            {
                return new Page(FPDF_LoadPage(handle, number));
            }

            public void Dispose()
            {
                if (handle != IntPtr.Zero)
                {
                    FPDF_CloseDocument(handle);
                    handle = IntPtr.Zero;
                }
                GC.KeepAlive(reader);
                input.Dispose();
            }
        }

        internal sealed class Page : IDisposable
        {
            private readonly IntPtr handle;
            private readonly float width;
            private readonly float height;

            public Page(IntPtr handle)
            {
                if (handle == IntPtr.Zero)
                    throw new InvalidDataException("无法读取 PDF 页面。");
                this.handle = handle;
                width = FPDF_GetPageWidthF(handle);
                height = FPDF_GetPageHeightF(handle);
            }

            public double Width { get { return width; } }
            public double Height { get { return height; } }

            public bool TryRemovePreviewMarkers(Color firstColor, Color secondColor,
                out PointF first, out PointF second)
            {
                first = second = PointF.Empty;
                IntPtr firstObject = IntPtr.Zero, secondObject = IntPtr.Zero;
                int count = FPDFPage_CountObjects(handle);
                for (int index = count - 1; index >= 0; index--)
                {
                    IntPtr obj = FPDFPage_GetObject(handle, index);
                    if (FPDFPageObj_GetType(obj) != 3)
                        continue;
                    float left, bottom, right, top;
                    if (FPDFPageObj_GetBounds(obj, out left, out bottom, out right, out top) == 0 ||
                        right - left > 40 || top - bottom > 40)
                        continue;
                    int match = PreviewMarkerId(obj, firstColor, secondColor);
                    if (match == 0)
                        continue;
                    Point a = DevicePoint(left, top), b = DevicePoint(right, bottom);
                    var position = new PointF(Math.Min(a.X, b.X) / 8F, Math.Min(a.Y, b.Y) / 8F);
                    if (match == 1 && firstObject == IntPtr.Zero)
                    {
                        firstObject = obj;
                        first = position;
                    }
                    if (match == 2 && secondObject == IntPtr.Zero)
                    {
                        secondObject = obj;
                        second = position;
                    }
                    if (firstObject != IntPtr.Zero && secondObject != IntPtr.Zero)
                        return RemoveObject(firstObject) && RemoveObject(secondObject);
                }
                return false;
            }

            private bool RemoveObject(IntPtr obj)
            {
                if (FPDFPage_RemoveObject(handle, obj) == 0)
                    return false;
                FPDFPageObj_Destroy(obj);
                return true;
            }

            private static int PreviewMarkerId(IntPtr obj, Color first, Color second)
            {
                IntPtr bitmap = FPDFImageObj_GetBitmap(obj);
                if (bitmap == IntPtr.Zero)
                    return 0;
                try
                {
                    int w = FPDFBitmap_GetWidth(bitmap), h = FPDFBitmap_GetHeight(bitmap);
                    int format = FPDFBitmap_GetFormat(bitmap), stride = FPDFBitmap_GetStride(bitmap);
                    IntPtr buffer = FPDFBitmap_GetBuffer(bitmap);
                    int pixelSize = format == 2 ? 3 : ((format == 3 || format == 4) ? 4 : 0);
                    if (w < 4 || h < 4 || pixelSize == 0 || buffer == IntPtr.Zero)
                        return 0;
                    if (!MatchesColor(buffer, stride, pixelSize, 3 * w / 4, h / 4, Color.Blue) ||
                        !MatchesColor(buffer, stride, pixelSize, w / 4, 3 * h / 4, Color.Yellow) ||
                        !MatchesColor(buffer, stride, pixelSize, 3 * w / 4, 3 * h / 4, Color.Cyan))
                        return 0;
                    if (MatchesColor(buffer, stride, pixelSize, w / 4, h / 4, first))
                        return 1;
                    return MatchesColor(buffer, stride, pixelSize, w / 4, h / 4, second) ? 2 : 0;
                }
                finally { FPDFBitmap_Destroy(bitmap); }
            }

            private static bool MatchesColor(IntPtr data, int stride, int size, int x, int y, Color color)
            {
                int offset = stride * y + size * x;
                const int tolerance = 25; // Office may convert an exported picture to JPEG.
                return Math.Abs(Marshal.ReadByte(data, offset) - color.B) <= tolerance &&
                    Math.Abs(Marshal.ReadByte(data, offset + 1) - color.G) <= tolerance &&
                    Math.Abs(Marshal.ReadByte(data, offset + 2) - color.R) <= tolerance;
            }

            public List<PdfRule> ReadRules()
            {
                var lines = new List<PdfRule>();
                int count = FPDFPage_CountObjects(handle);
                for (int i = 0; i < count; i++)
                {
                    IntPtr path = FPDFPage_GetObject(handle, i);
                    if (FPDFPageObj_GetType(path) != 2)
                        continue;

                    float left, bottom, right, top;
                    if (FPDFPageObj_GetBounds(path, out left, out bottom, out right, out top) == 0)
                        continue;
                    Point first = DevicePoint(left, top);
                    Point last = DevicePoint(right, bottom);
                    double x1 = Math.Max(0, Math.Min(first.X, last.X) / 8.0);
                    double x2 = Math.Min(width, Math.Max(first.X, last.X) / 8.0);
                    double y1 = Math.Max(0, Math.Min(first.Y, last.Y) / 8.0);
                    double y2 = Math.Min(height, Math.Max(first.Y, last.Y) / 8.0);
                    if (x2 - x1 >= 14 && y2 - y1 >= 0 && y2 - y1 <= 2.5)
                        lines.Add(new PdfRule(true, (y1 + y2) / 2, x1, x2));
                    else if (y2 - y1 >= 8 && x2 - x1 >= 0 && x2 - x1 <= 2.5)
                        lines.Add(new PdfRule(false, (x1 + x2) / 2, y1, y2));
                }
                return lines;
            }

            public Bitmap Render(int dpi, int maxSide = Int32.MaxValue)
            {
                double scale = Math.Min(dpi / 72.0, maxSide / Math.Max((double)width, height));
                double scaledWidth = Math.Ceiling(width * scale);
                double scaledHeight = Math.Ceiling(height * scale);
                if (!(scaledWidth >= 1 && scaledHeight >= 1 && scaledWidth * scaledHeight <= 40000000))
                    throw new InvalidDataException("页面尺寸过大或无效。导出图片时可尝试降低分辨率。");

                var result = new Bitmap((int)scaledWidth, (int)scaledHeight, PixelFormat.Format32bppRgb);
                try
                {
                    result.SetResolution(dpi, dpi);
                    var bounds = new Rectangle(0, 0, result.Width, result.Height);
                    BitmapData data = result.LockBits(bounds, ImageLockMode.WriteOnly, result.PixelFormat);
                    try
                    {
                        IntPtr surface = FPDFBitmap_CreateEx(result.Width, result.Height, 3, data.Scan0, data.Stride);
                        if (surface == IntPtr.Zero)
                            throw new InvalidOperationException("无法分配 PDF 页面图像。");
                        try
                        {
                            FPDFBitmap_FillRect(surface, 0, 0, result.Width, result.Height, 0xffffffff);
                            FPDF_RenderPageBitmap(surface, handle, 0, 0, result.Width, result.Height, 0, 1);
                        }
                        finally { FPDFBitmap_Destroy(surface); }
                    }
                    finally { result.UnlockBits(data); }
                    return result;
                }
                catch
                {
                    result.Dispose();
                    throw;
                }
            }

            public List<PdfMark> ReadMarks()
            {
                var result = new List<PdfMark>();
                IntPtr text = FPDFText_LoadPage(handle);
                if (text == IntPtr.Zero)
                    return result;
                try
                {
                    int count = FPDFText_CountChars(text);
                    int previous = -1;
                    bool space = false;
                    for (int i = 0; i < count; i++)
                    {
                        uint code = FPDFText_GetUnicode(text, i);
                        if (code == 10 || code == 13)
                        {
                            previous = -1;
                            space = false;
                            continue;
                        }
                        if (code == 9 || code == 32)
                        {
                            space = true;
                            continue;
                        }
                        if (code < 33 || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff) ||
                            (code >= 0xfffe && code <= 0xffff))
                            continue;
                        string value = Char.ConvertFromUtf32((int)code);
                        if (String.IsNullOrWhiteSpace(value))
                        {
                            space = true;
                            continue;
                        }
                        double left, right, bottom, top, originX, originY;
                        if (FPDFText_GetCharBox(text, i, out left, out right, out bottom, out top) == 0 ||
                            FPDFText_GetCharOrigin(text, i, out originX, out originY) == 0)
                            continue;
                        Point a = DevicePoint(left, top);
                        Point b = DevicePoint(right, bottom);
                        Point origin = DevicePoint(originX, originY);
                        double x1 = Math.Min(a.X, b.X) / 8.0;
                        double x2 = Math.Max(a.X, b.X) / 8.0;
                        double glyphHeight = Math.Max(2, Math.Abs(a.Y - b.Y) / 8.0);
                        double size = FPDFText_GetFontSize(text, i);
                        int weight = FPDFText_GetFontWeight(text, i);
                        result.Add(new PdfMark(value, x1, x2, origin.Y / 8.0, glyphHeight, size, weight >= 600,
                            i, previous, space));
                        previous = i;
                        space = false;
                    }
                }
                finally { FPDFText_ClosePage(text); }
                return result;
            }

            private Point DevicePoint(double x, double y)
            {
                int dx, dy;
                FPDF_PageToDevice(handle, 0, 0, (int)Math.Round(width * 8), (int)Math.Round(height * 8),
                    0, x, y, out dx, out dy);
                return new Point(dx, dy);
            }

            public void Dispose() { FPDF_ClosePage(handle); }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct FileAccess
        {
            public uint Length;
            public IntPtr Read;
            public IntPtr Parameter;
        }

        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int BlockReader(IntPtr parameter, uint position, IntPtr buffer, uint length);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibraryEx(string file, IntPtr handle, uint flags);
        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FreeLibrary(IntPtr handle);
        [DllImport("pdfium.dll")] private static extern void FPDF_InitLibrary();
        [DllImport("pdfium.dll")] private static extern void FPDF_DestroyLibrary();
        [DllImport("pdfium.dll")] private static extern void FPDF_CloseDocument(IntPtr document);
        [DllImport("pdfium.dll")] private static extern uint FPDF_GetLastError();
        [DllImport("pdfium.dll")] private static extern IntPtr FPDF_LoadCustomDocument(ref FileAccess file, string password);
        [DllImport("pdfium.dll")] private static extern int FPDF_GetPageCount(IntPtr document);
        [DllImport("pdfium.dll")] private static extern IntPtr FPDF_LoadPage(IntPtr document, int index);
        [DllImport("pdfium.dll")] private static extern void FPDF_ClosePage(IntPtr page);
        [DllImport("pdfium.dll")] private static extern float FPDF_GetPageWidthF(IntPtr page);
        [DllImport("pdfium.dll")] private static extern float FPDF_GetPageHeightF(IntPtr page);
        [DllImport("pdfium.dll")] private static extern int FPDF_PageToDevice(IntPtr page, int x, int y, int width, int height,
            int rotation, double pageX, double pageY, out int deviceX, out int deviceY);
        [DllImport("pdfium.dll")] private static extern IntPtr FPDFBitmap_CreateEx(int width, int height, int format, IntPtr buffer, int stride);
        [DllImport("pdfium.dll")] private static extern void FPDFBitmap_FillRect(IntPtr bitmap, int x, int y, int width, int height, uint color);
        [DllImport("pdfium.dll")] private static extern void FPDFBitmap_Destroy(IntPtr bitmap);
        [DllImport("pdfium.dll")] private static extern void FPDF_RenderPageBitmap(IntPtr bitmap, IntPtr page,
            int x, int y, int width, int height, int rotation, int flags);
        [DllImport("pdfium.dll")] private static extern IntPtr FPDFText_LoadPage(IntPtr page);
        [DllImport("pdfium.dll")] private static extern void FPDFText_ClosePage(IntPtr text);
        [DllImport("pdfium.dll")] private static extern int FPDFText_CountChars(IntPtr text);
        [DllImport("pdfium.dll")] private static extern uint FPDFText_GetUnicode(IntPtr text, int index);
        [DllImport("pdfium.dll")] private static extern int FPDFText_GetCharBox(IntPtr text, int index,
            out double left, out double right, out double bottom, out double top);
        [DllImport("pdfium.dll")] private static extern int FPDFText_GetCharOrigin(IntPtr text, int index,
            out double x, out double y);
        [DllImport("pdfium.dll")] private static extern double FPDFText_GetFontSize(IntPtr text, int index);
        [DllImport("pdfium.dll")] private static extern int FPDFText_GetFontWeight(IntPtr text, int index);
        [DllImport("pdfium.dll")] private static extern int FPDFPage_CountObjects(IntPtr page);
        [DllImport("pdfium.dll")] private static extern IntPtr FPDFPage_GetObject(IntPtr page, int index);
        [DllImport("pdfium.dll")] private static extern int FPDFPageObj_GetType(IntPtr obj);
        [DllImport("pdfium.dll")] private static extern int FPDFPageObj_GetBounds(IntPtr obj,
            out float left, out float bottom, out float right, out float top);
        [DllImport("pdfium.dll")] private static extern IntPtr FPDFImageObj_GetBitmap(IntPtr obj);
        [DllImport("pdfium.dll")] private static extern int FPDFBitmap_GetWidth(IntPtr bitmap);
        [DllImport("pdfium.dll")] private static extern int FPDFBitmap_GetHeight(IntPtr bitmap);
        [DllImport("pdfium.dll")] private static extern int FPDFBitmap_GetFormat(IntPtr bitmap);
        [DllImport("pdfium.dll")] private static extern int FPDFBitmap_GetStride(IntPtr bitmap);
        [DllImport("pdfium.dll")] private static extern IntPtr FPDFBitmap_GetBuffer(IntPtr bitmap);
        [DllImport("pdfium.dll")] private static extern int FPDFPage_RemoveObject(IntPtr page, IntPtr obj);
        [DllImport("pdfium.dll")] private static extern void FPDFPageObj_Destroy(IntPtr obj);
    }
}
