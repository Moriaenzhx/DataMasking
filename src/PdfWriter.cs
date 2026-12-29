using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace dataMasking
{
    // Fresh, image-only PDF. No original object, incremental revision, action or text layer is retained.
    internal sealed class PdfWriter
    {
        private readonly Stream stream;
        private readonly List<long> offsets = new List<long>();
        private readonly List<string> pages = new List<string>();

        internal PdfWriter(Stream target)
        {
            stream = target;
            Write("%PDF-1.5\n%");
            stream.Write(new byte[] { 226, 227, 207, 211, 10 }, 0, 5);
            Object(1);
            Write("<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        }
        private void Write(string value)
        {
            var bytes = Encoding.ASCII.GetBytes(value);
            stream.Write(bytes, 0, bytes.Length);
        }
        private void Object(int number)
        {
            while (offsets.Count < number) offsets.Add(0);
            offsets[number - 1] = stream.Position;
            Write(number + " 0 obj\n");
        }

        internal void Page(BitmapSource pixels, double width, double height, CancellationToken token)
        {
            int page = 3 + 3 * pages.Count;
            string w = width.ToString("0.####", CultureInfo.InvariantCulture);
            string h = height.ToString("0.####", CultureInfo.InvariantCulture);
            pages.Add(page + " 0 R");
            Object(page);
            Write("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + w + " " + h + "] /Resources << /XObject << /Image0 " +
                (page + 1) + " 0 R >> >> /Contents " + (page + 2) + " 0 R >>\nendobj\n");
            Object(page + 1);
            using (var data = Compress(pixels, token))
            {
                Write("<< /Type /XObject /Subtype /Image /Width " + pixels.PixelWidth + " /Height " + pixels.PixelHeight +
                    " /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length " + data.Length + " >>\nstream\n");
                data.WriteTo(stream);
                Write("\nendstream\nendobj\n");
            }
            Object(page + 2);
            string draw = "q\n" + w + " 0 0 " + h + " 0 0 cm\n/Image0 Do\nQ\n";
            Write("<< /Length " + draw.Length + " >>\nstream\n" + draw + "endstream\nendobj\n");
        }

        private static MemoryStream Compress(BitmapSource source, CancellationToken token)
        {
            var rgb = new FormatConvertedBitmap(source, PixelFormats.Rgb24, null, 0);
            byte[] bytes = new byte[rgb.PixelWidth * rgb.PixelHeight * 3];
            rgb.CopyPixels(bytes, rgb.PixelWidth * 3, 0);
            var result = new MemoryStream();
            // The .NET Framework deflater emits raw DEFLATE. PDF FlateDecode expects a zlib envelope.
            result.WriteByte(0x78); result.WriteByte(0x9C);
            uint a = 1, b = 0;
            using (var deflate = new DeflateStream(result, CompressionLevel.Optimal, true))
            {
                for (int start = 0; start < bytes.Length; start += 4096)
                {
                    token.ThrowIfCancellationRequested();
                    int end = Math.Min(bytes.Length, start + 4096);
                    deflate.Write(bytes, start, end - start);
                    for (int i = start; i < end; i++) { a += bytes[i]; b += a; }
                    a %= 65521; b %= 65521;
                }
            }
            result.WriteByte((byte)(b >> 8)); result.WriteByte((byte)b);
            result.WriteByte((byte)(a >> 8)); result.WriteByte((byte)a);
            return result;
        }

        internal void Finish()
        {
            if (pages.Count == 0) throw new InvalidDataException("PDF 不包含页面。");
            Object(2);
            Write("<< /Type /Pages /Count " + pages.Count + " /Kids [" + String.Join(" ", pages) + "] >>\nendobj\n");
            long xref = stream.Position;
            int count = offsets.Count + 1;
            Write("xref\n0 " + count + "\n0000000000 65535 f \n");
            foreach (long offset in offsets) Write(offset.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
            Write("trailer\n<< /Size " + count + " /Root 1 0 R >>\nstartxref\n" + xref + "\n%%EOF\n");
        }
    }
}
