using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows;

namespace dataMasking
{
    // PDFium is process-wide and not thread safe. Keep all calls, including closing a page,
    // inside the same gate. No native pointers escape while OCR or UI work is running.
    internal sealed class PdfEngine : IDisposable
    {
        private const string Dll = "dataMasking-pdfium-8230-x64.dll";
        private const string Digest = "1e87882fd4e480fc1ced12d6fb5c1b39f0d920f00a228832422cc8bbc128cb8f";
        private static readonly object Gate = new object();
        private static int instances;
        private static bool loaded;
        private static readonly Regex Values = new Regex(@"\d+(?:[.,，．:/-]\d+)*");
        private GCHandle source;
        private IntPtr document;
        internal readonly int Count;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibraryEx(string file, IntPtr handle, uint flags);
        [DllImport(Dll)] private static extern void FPDF_InitLibrary();
        [DllImport(Dll)] private static extern void FPDF_DestroyLibrary();
        [DllImport(Dll)] private static extern IntPtr FPDF_LoadMemDocument64(IntPtr data, UIntPtr length, IntPtr password);
        [DllImport(Dll)] private static extern void FPDF_CloseDocument(IntPtr doc);
        [DllImport(Dll)] private static extern int FPDF_GetPageCount(IntPtr doc);
        [DllImport(Dll)] private static extern IntPtr FPDF_LoadPage(IntPtr doc, int index);
        [DllImport(Dll)] private static extern void FPDF_ClosePage(IntPtr page);
        [DllImport(Dll)] private static extern float FPDF_GetPageWidthF(IntPtr page);
        [DllImport(Dll)] private static extern float FPDF_GetPageHeightF(IntPtr page);
        [DllImport(Dll)] private static extern IntPtr FPDFBitmap_CreateEx(int w, int h, int format, IntPtr data, int stride);
        [DllImport(Dll)] private static extern void FPDFBitmap_Destroy(IntPtr bitmap);
        [DllImport(Dll)] private static extern int FPDFBitmap_FillRect(IntPtr bitmap, int x, int y, int w, int h, uint argb);
        [DllImport(Dll)] private static extern void FPDF_RenderPageBitmap(IntPtr bitmap, IntPtr page, int x, int y, int w, int h, int rotation, int flags);
        [DllImport(Dll)] private static extern int FPDFPage_CountObjects(IntPtr page);
        [DllImport(Dll)] private static extern IntPtr FPDFPage_GetObject(IntPtr page, int index);
        [DllImport(Dll)] private static extern int FPDFPageObj_GetType(IntPtr obj);
        [DllImport(Dll)] private static extern IntPtr FPDFText_LoadPage(IntPtr page);
        [DllImport(Dll)] private static extern void FPDFText_ClosePage(IntPtr text);
        [DllImport(Dll)] private static extern int FPDFText_CountChars(IntPtr text);
        [DllImport(Dll)] private static extern uint FPDFText_GetUnicode(IntPtr text, int index);
        [DllImport(Dll)] private static extern int FPDFText_GetCharBox(IntPtr text, int index, out double l, out double r, out double b, out double t);
        [DllImport(Dll)] private static extern int FPDF_PageToDevice(IntPtr page, int x, int y, int w, int h, int rotation,
            double px, double py, out int dx, out int dy);

        private static void LoadEngine()
        {
            if (loaded) return;
            var folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "dataMasking", "lib");
            Directory.CreateDirectory(folder);
            var path = Path.Combine(folder, Dll);
            if (!File.Exists(path))
            {
                string temp = path + "." + Guid.NewGuid().ToString("N");
                try
                {
                    using (var embedded = typeof(PdfEngine).Assembly.GetManifestResourceStream("pdfium.x64"))
                    using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                        embedded.CopyTo(output);
                    try { File.Move(temp, path); }
                    catch (IOException) { if (!File.Exists(path)) throw; }
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
            using (var sha = SHA256.Create())
            using (var check = File.OpenRead(path))
            {
                if (!BitConverter.ToString(sha.ComputeHash(check)).Replace("-", "").Equals(Digest, StringComparison.OrdinalIgnoreCase))
                    throw new IOException("PDF 组件校验失败，请移除 " + path + " 后重试。");
                // Resolve only by full path, with system dependencies restricted to System32.
                if (LoadLibraryEx(path, IntPtr.Zero, 0x800) == IntPtr.Zero)
                    throw new IOException("无法加载本机 PDF 组件。");
            }
            loaded = true;
        }

        internal PdfEngine(byte[] bytes)
        {
            lock (Gate)
            {
                LoadEngine();
                if (instances == 0) FPDF_InitLibrary();
                instances++;
                try
                {
                    source = GCHandle.Alloc(bytes, GCHandleType.Pinned);
                    document = FPDF_LoadMemDocument64(source.AddrOfPinnedObject(), (UIntPtr)bytes.Length, IntPtr.Zero);
                    if (document == IntPtr.Zero || (Count = FPDF_GetPageCount(document)) <= 0)
                        throw new InvalidDataException("无法打开 PDF，请检查文档是否加密、损坏或没有页面。");
                }
                catch { Dispose(); throw; }
            }
        }
        public void Dispose()
        {
            lock (Gate)
            {
                if (!source.IsAllocated) return;
                if (document != IntPtr.Zero) FPDF_CloseDocument(document);
                document = IntPtr.Zero;
                source.Free();
                if (--instances == 0) FPDF_DestroyLibrary();
            }
        }

        internal Picture Render(BatchItem item, PageReview scan, CancellationToken token)
        {
            lock (Gate)
            {
                token.ThrowIfCancellationRequested();
                var page = FPDF_LoadPage(document, item.Sequence - 1);
                if (page == IntPtr.Zero) throw new InvalidDataException("无法读取第 " + item.Sequence + " 页。");
                try
                {
                    double width = FPDF_GetPageWidthF(page), height = FPDF_GetPageHeightF(page);
                    if (!(width > 0 && height > 0 && width < 100000 && height < 100000))
                        throw new InvalidDataException("PDF 页面尺寸无效。");
                    double scale = Math.Min(192.0 / 72, 3200 / Math.Max(width, height));
                    int w = Math.Max(1, (int)Math.Round(width * scale)), h = Math.Max(1, (int)Math.Round(height * scale));
                    byte[] pixels = new byte[w * h * 4];
                    var pin = GCHandle.Alloc(pixels, GCHandleType.Pinned);
                    try
                    {
                        IntPtr bitmap = FPDFBitmap_CreateEx(w, h, 4, pin.AddrOfPinnedObject(), w * 4); // BGRA
                        if (bitmap == IntPtr.Zero) throw new InvalidDataException("无法生成 PDF 页面。");
                        try
                        {
                            FPDFBitmap_FillRect(bitmap, 0, 0, w, h, 0xffffffff);
                            FPDF_RenderPageBitmap(bitmap, page, 0, 0, w, h, 0, 1); // Include annotations.
                        }
                        finally { FPDFBitmap_Destroy(bitmap); }
                    }
                    finally { pin.Free(); }
                    token.ThrowIfCancellationRequested();
                    var image = Picture.FromPixels(w, h, pixels, item.Filename + " · 第 " + item.Sequence + " 页");
                    if (scan != null)
                    {
                        scan.Width = width; scan.Height = height;
                        scan.UseOcr = NeedsOcr(page);
                        ReadNumbers(page, image, scan, token);
                    }
                    return image;
                }
                finally { FPDF_ClosePage(page); }
            }
        }

        private static bool NeedsOcr(IntPtr page)
        {
            int count = FPDFPage_CountObjects(page);
            for (int i = 0; i < count; i++)
            {
                int type = FPDFPageObj_GetType(FPDFPage_GetObject(page, i));
                if (type == 3 || type == 5) return true; // Image or nested form.
            }
            return false;
        }

        private static void ReadNumbers(IntPtr page, Picture image, PageReview review, CancellationToken token)
        {
            var text = FPDFText_LoadPage(page);
            if (text == IntPtr.Zero) { review.UseOcr = true; return; }
            try
            {
                int count = FPDFText_CountChars(text);
                if (count > 1000000) throw new InvalidDataException("PDF 单页字符过多，请先拆分。");
                var content = new StringBuilder();
                var boxes = new List<Int32Rect>();
                for (int i = 0; i < count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    uint ch = FPDFText_GetUnicode(text, i);
                    if (ch == 0 || ch == 0xfffd) review.UseOcr = true;
                    char c = ch > 65535 ? ' ' : (char)ch;
                    double l, r, b, t;
                    int x0, y0, x1, y1;
                    if ((!Char.IsDigit(c) && ".,，．:/-".IndexOf(c) < 0) ||
                        FPDFText_GetCharBox(text, i, out l, out r, out b, out t) == 0 ||
                        FPDF_PageToDevice(page, 0, 0, image.Width, image.Height, 0, l, t, out x0, out y0) == 0 ||
                        FPDF_PageToDevice(page, 0, 0, image.Width, image.Height, 0, r, b, out x1, out y1) == 0)
                    {
                        if (Char.IsDigit(c)) review.UseOcr = true;
                        content.Append(' '); boxes.Add(Int32Rect.Empty); continue;
                    }
                    var box = image.Clip(Math.Min(x0, x1), Math.Min(y0, y1), Math.Max(x0, x1), Math.Max(y0, y1));
                    if (box.Width == 0 || box.Height == 0)
                    {
                        review.UseOcr = true; content.Append(' '); boxes.Add(Int32Rect.Empty); continue;
                    }
                    if (boxes.Count != 0)
                    {
                        var prev = boxes[boxes.Count - 1];
                        if (prev.Width > 0 && (box.X < prev.X - 2 || box.X > prev.X + prev.Width + Math.Max(prev.Height, box.Height) ||
                            box.Y > prev.Y + prev.Height + 1 || prev.Y > box.Y + box.Height + 1))
                        { content.Append(' '); boxes.Add(Int32Rect.Empty); }
                    }
                    content.Append(c); boxes.Add(box);
                }
                using (var aliases = new DigitAliases())
                foreach (Match value in Values.Matches(content.ToString()))
                {
                    var glyphs = boxes.GetRange(value.Index, value.Length);
                    int x = glyphs.Min(g => g.X), y = glyphs.Min(g => g.Y);
                    int right = glyphs.Max(g => g.X + g.Width), bottom = glyphs.Max(g => g.Y + g.Height);
                    var area = image.Clip(x - 2, y - 2, right + 2, bottom + 2);
                    var ink = image.Clip(x, y, right, bottom);
                    review.Item.Fields.Add(Field.FromNumber(image, ink, area, value.Value, aliases));
                }
            }
            finally { FPDFText_ClosePage(text); }
        }
    }
}
