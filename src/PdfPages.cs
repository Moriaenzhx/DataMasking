using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace dataMasking
{
    internal sealed class PageReview
    {
        internal BatchItem Item;
        internal string Source;
        internal bool UseOcr;
        internal double Width, Height;
        internal bool NeedsReview
        {
            get { return Item.Stage != BatchStage.Ready || !Item.Reviewed && !Item.Fields.Any(f => f.Enabled); }
        }
        public override string ToString()
        {
            return "第 " + Item.Sequence + " 页   ·   " + Item.Fields.Count(f => f.Enabled) + " 处" +
                (NeedsReview ? "   待确认" : Item.Reviewed ? "   已复核" : "");
        }
    }

    internal static class PdfPages
    {
        internal static async Task<List<PageReview>> ScanAsync(byte[] bytes, string path, ReviewSettings defaults,
            Action<string> report, CancellationToken token)
        {
            var pages = new List<PageReview>();
            using (var pdf = new PdfEngine(bytes))
            {
                for (int i = 0; i < pdf.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    string progress = "第 " + (i + 1) + " / " + pdf.Count + " 页";
                    report(progress + "  ·  正在定位数字…");
                    var item = new BatchItem(path, i + 1, defaults) { Stage = BatchStage.Ready };
                    var page = new PageReview { Item = item };
                    var picture = pdf.Render(item, page, token);
                    item.Fingerprint = BatchItem.Identify(picture);
                    page.Source = item.Fields.Count == 0 ? "本机 OCR" : page.UseOcr ? "文字层与本机 OCR" : "PDF 文字层";
                    if (page.UseOcr || item.Fields.Count == 0)
                    {
                        report(progress + "  ·  本机 OCR 补识别…");
                        try
                        {
                            var extra = await Reader.ScanAsync(picture, true, null, token).ConfigureAwait(false);
                            var native = item.Fields.ToArray();
                            item.Fields.AddRange(extra.Where(f => !native.Any(n =>
                                Field.CoversMiddle(n.Bounds, f.Ink) || Field.CoversMiddle(f.Bounds, n.Ink))));
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex) { item.Error = ex.GetBaseException().Message; item.Stage = BatchStage.OcrError; }
                    }
                    item.Fields = item.Fields.OrderBy(f => f.Ink.Y).ThenBy(f => f.Ink.X).ToList();
                    pages.Add(page);
                }
            }
            return pages;
        }

        private static Picture Verify(PdfEngine pdf, BatchItem item, CancellationToken token)
        {
            Picture picture = pdf.Render(item, null, token);
            if (BatchItem.Identify(picture) != item.Fingerprint)
                throw new InvalidDataException("PDF 页面渲染发生变化，请重新导入。");
            return picture;
        }
        internal static Picture Open(byte[] bytes, BatchItem item, CancellationToken token)
        {
            using (var pdf = new PdfEngine(bytes)) return Verify(pdf, item, token);
        }

        internal static void Save(byte[] bytes, List<PageReview> reviews, Stream output, Action<string> report, CancellationToken token)
        {
            using (var pdf = new PdfEngine(bytes))
            {
                if (pdf.Count != reviews.Count || reviews.Any(p => p.NeedsReview))
                    throw new InvalidOperationException("请先复核没有勾选区域或识别失败的页面。");
                var writer = new PdfWriter(output);
                foreach (var review in reviews)
                {
                    var item = review.Item;
                    report("正在重建 PDF  ·  第 " + item.Sequence + " / " + reviews.Count + " 页");
                    var picture = Verify(pdf, item, token);
                    var pixels = Painter.Render(picture, item.Capture(), token);
                    writer.Page(pixels, review.Width, review.Height, token);
                }
                writer.Finish();
            }
        }
    }
}
