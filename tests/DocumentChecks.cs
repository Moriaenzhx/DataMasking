using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Xml.Linq;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;

namespace dataMasking
{
    internal static class DocumentChecks
    {
        private static readonly CancellationToken None = CancellationToken.None;
        private static void Check(bool value, string why) { Checks.Check(value, why); }

        private static void WordFixture(string path)
        {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
            Func<string, XElement> run = value => new XElement(w + "r", new XElement(w + "t", value));
            using (var file = File.Create(path))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                OfficeXml.Put(zip, "word/document.xml", new XElement(w + "document", new XElement(w + "body",
                    new XElement(w + "p", run("设备 AB-71"), run("34  林"), run("小星 138"), run("77552468")),
                    new XElement(w + "tbl", new XElement(w + "tr", new XElement(w + "tc",
                        new XElement(w + "p", run("48,206.75 元"))))),
                    new XElement(w + "p", new XElement(w + "del", run("隐藏 91531")),
                        new XElement(w + "r", new XElement(w + "instrText", "91531"), new XElement(w + "drawing"))))));
                OfficeXml.Put(zip, "word/_rels/document.xml.rels", new XElement(rel + "Relationships",
                    new XElement(rel + "Relationship", new XAttribute("Id", "rId1"), new XAttribute("Type",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"), new XAttribute("Target", "header1.xml")),
                    new XElement(rel + "Relationship", new XAttribute("Id", "rId2"), new XAttribute("Target", "https://example.org/91531"),
                        new XAttribute("TargetMode", "External"))));
                OfficeXml.Put(zip, "word/header1.xml", new XElement(w + "hdr", new XElement(w + "p", run("工号 2209"))));
                OfficeXml.Put(zip, "word/comments.xml", new XElement(w + "comments", run("91531")));
                OfficeXml.Put(zip, "docProps/core.xml", new XElement("private", "91531"));
            }
        }

        private static void CheckText()
        {
            var rules = new MaskRules(Method.Cover, true, "", "林小星");
            foreach (var encoding in new[] { Encoding.UTF8, Encoding.Unicode, Encoding.BigEndianUnicode, Encoding.GetEncoding(936) })
            {
                string csv = "名称,编号,读数\r\n林小星,AB-７０８１,\"48,206.75\"\r\n";
                var bytes = encoding.GetPreamble().Concat(encoding.GetBytes(csv)).ToArray();
                var text = TextMask.Process(bytes, ".csv", rules, None);
                string expected = "名称,编号,读数\r\n***,AB-****,\"**,***.**\"\r\n";
                Check(text.After == expected && text.Count == 3 &&
                    text.Content.SequenceEqual(encoding.GetPreamble().Concat(encoding.GetBytes(expected))), "CSV encoding, quotes or Unicode digits changed.");
                Check(text.Marks.Select(m => text.After.Substring(m.Start, m.Length)).SequenceEqual(
                    new[] { "***", "****", "**,***.**" }), "CSV preview marks drifted from the output.");
            }
            var custom = TextMask.Process(Encoding.UTF8.GetBytes("A1,2,3,\"4,000\""), ".csv",
                new MaskRules(Method.Substitute, true, "值,示例", ""), None);
            Check(custom.After == "\"A值,示例\",\"值,示例\",\"值,示例\",\"值,示例\"", "Quoted custom CSV values failed.");
            Check(custom.Marks.Count == 4 && custom.Marks.All(m => custom.After.Substring(m.Start, m.Length) == "值,示例"),
                "Extra quotes changed highlight positions.");
            var kw = TextMask.Process(Encoding.UTF8.GetBytes("记录 A1\t联系人林小星\r\n"), ".tsv",
                new MaskRules(Method.Substitute, false, "客人", "林小星"), None);
            Check(kw.After == "记录 A1\t联系人客人\r\n", "Keywords-only handling failed.");
            Console.WriteLine("PASS  TXT/CSV/TSV encodings, delimiters, keyword and number rules");
        }

        private static void WritePdf(string path)
        {
            using (var writer = new PdfDocumentBuilder())
            {
                var font = writer.AddStandard14Font(Standard14Font.Helvetica);
                var page = writer.AddPage(440, 250);
                page.AddText("Monthly report", 22, new PdfPoint(32, 195), font);
                page.AddText("ID: AB-7134      Value: 48,206.75", 18, new PdfPoint(32, 136), font);
                page.AddText("Phone: 13877552468    Rate: 68.2%", 16, new PdfPoint(32, 80), font);
                writer.AddPage(300, 180);
                File.WriteAllBytes(path, writer.Build());
            }
        }

        internal static async Task Run(Workbench main, string work, Picture sample)
        {
            CheckText();
            var original = main.Document;
            string word = Path.Combine(work, "简报.docx"), pdf = Path.Combine(work, "报告.pdf"), md = Path.Combine(work, "记录.md");
            WordFixture(word);
            WritePdf(pdf);
            File.WriteAllText(md, "设备 AB-7134\n\n金额 48,206.75 元。");
            await main.ImportFileAsync(word);
            var desk = main.Documents;
            var window = desk.Window;
            window.ShowInTaskbar = false; window.Left = -20000; window.Top = -20000;
            window.Width = 1130; window.Height = 745;
            try
            {
                var item = desk.Items.Single();
                Check(item.CanSave && item.Count == 4, "Word import failed: " + item.Error);
                await main.OpenBatchAsync(new[] { md, pdf, word });
                Check(desk.Items.Count == 3 && main.Document == original, "Document queue replaced original screenshot or duplicated input.");
                var list = (ListBox)window.FindName("Files");
                list.SelectedIndex = 0;
                ((TextBox)window.FindName("Words")).Text = "林小星";
                ((ComboBox)window.FindName("Mode")).SelectedIndex = (int)Method.Cover;
                for (int i = 0; i < 150 && desk.Busy; i++) await Task.Delay(25);
                Check(!desk.Busy && item.Count == 5 && item.Result.After.Contains("AB-****  *** ***********") &&
                    item.Result.After.Contains("**,***.** 元") && item.Result.After.Contains("工号 ****"), "Split-run and header masking failed.");
                Check(item.Result.Marks.Count == 5 && item.Result.Marks.All(m => item.Result.After[m.Start] == '*'),
                    "Editable Word preview did not mark each replacement.");
                ((Button)window.FindName("ApplyAll")).RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                for (int i = 0; i < 150 && desk.Busy; i++) await Task.Delay(25);
                Check(desk.Items[1].Result.After.Contains("AB-****") && desk.Items[2].Rules.Mode == Method.RandomDigits,
                    "Text rules were not shared correctly or altered another format.");
                Checks.Snapshot(window, "word");
                list.SelectedIndex = 2;
                var report = desk.Items[2];
                Check(report.Pages != null && report.Pages.Count == 2 && !report.CanSave && report.Pages[1].NeedsReview,
                    "An empty PDF page was not flagged for review. " + report.Error);
                Check(report.Pages[0].Source == "PDF 文字层" && report.Pages[0].Item.Fields.Select(f => f.Original)
                    .SequenceEqual(new[] { "7134", "48,206.75", "13877552468", "68.2" }), "Exact PDF numeric text extraction failed.");
                try { report.Save(Path.Combine(work, "incomplete.pdf"), s => {}, None); throw new Exception("Unconfirmed page exported."); }
                catch (InvalidOperationException) { Check(!File.Exists(Path.Combine(work, "incomplete.pdf")), "Incomplete file was created."); }
                for (int i = 0; i < 150 && ((Image)window.FindName("Sheet")).Source == null; i++) await Task.Delay(25);
                Check(((Image)window.FindName("Sheet")).Source != null, "PDF preview did not render.");
                Checks.Snapshot(window, "pdf");
                var review = await desk.CreateEditorAsync(report, 1, None);
                review.Window.ShowInTaskbar = false; review.Window.WindowStartupLocation = WindowStartupLocation.Manual;
                review.Window.Left = -20000; review.Window.Top = -20000; review.Window.Show();
                review.AddManual(new Int32Rect(8, 10, 65, 30));
                ((Button)review.Window.FindName("BatchFinish")).RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                BatchDesk.SaveReview(report.Pages[1].Item, review);
                Check(report.CanSave && report.Pages[1].Item.Reviewed, "PDF review lost the manual cover.");
                string collision = Path.Combine(work, "脱敏文档-001.docx");
                File.WriteAllText(collision, "existing");
                await desk.ExportAsync(work, true);
                Check(File.ReadAllText(collision) == "existing" && desk.Items.All(i => File.Exists(i.Exported)) &&
                    File.ReadAllText(desk.Items[1].Exported) == desk.Items[1].Result.After, "Preview/export or collision guard failed.");
                try { item.Save(word, s => {}, None); throw new Exception("Overwrote the input Word document."); }
                catch (IOException) { Check(File.ReadAllBytes(word).SequenceEqual(item.Data), "Changed the input Word document."); }
                using (var stream = File.OpenRead(item.Exported))
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    foreach (var entry in zip.Entries)
                    using (var reader = new StreamReader(entry.Open()))
                    {
                        var xml = reader.ReadToEnd();
                        Check(!xml.Contains("91531") && !xml.Contains("77552468") && !xml.Contains("小星") &&
                            !xml.Contains("2209") && !xml.Contains("48,206.75"), "Sensitive content remained in " + entry.FullName);
                    }
                }
                using (var clean = UglyToad.PdfPig.PdfDocument.Open(report.Exported))
                {
                    Check(clean.NumberOfPages == 2 && clean.GetPages().All(p => p.Letters.Count == 0 && p.NumberOfImages == 1) &&
                        Math.Abs(clean.GetPage(1).Width - 440) < .1, "PDF contained plaintext or changed page dimensions.");
                    var cover = report.Pages[1].Item;
                    byte[] png;
                    Check(clean.GetPage(2).GetImages().Single().TryGetPng(out png), "Could not extract exported PDF page.");
                    using (var image = new MemoryStream(png))
                    {
                        var decoded = new System.Windows.Media.Imaging.PngBitmapDecoder(image,
                            System.Windows.Media.Imaging.BitmapCreateOptions.None, System.Windows.Media.Imaging.BitmapCacheOption.OnLoad);
                        var pixels = Checks.Bytes(decoded.Frames[0]);
                        Check(pixels.SequenceEqual(Checks.Bytes(Painter.Render(review.Document, cover.Capture(), None))) &&
                            pixels[4 * (review.Document.Width * 20 + 20)] == Painter.CoverColor.B, "PDF cover or flattened pixels changed.");
                    }
                }
                File.AppendAllText(md, "修改");
                string stale = Path.Combine(work, "stale.md");
                try { desk.Items[1].Save(stale, s => {}, None); throw new Exception("Stale source was exported."); }
                catch (IOException) { Check(!File.Exists(stale), "Stale output exists."); }
                Console.WriteLine("PASS  Editable Word, split runs, hidden data removal, multi-page PDF, manual review and safe batch export");
                string scanned = Path.Combine(work, "扫描.pdf");
                using (var output = File.Create(scanned))
                {
                    var writer = new PdfWriter(output);
                    writer.Page(sample.Image, sample.Width * .375, sample.Height * .375, None);
                    writer.Finish();
                }
                await desk.AddFilesAsync(new[] { scanned });
                var scan = desk.Items.Last();
                Check(scan.Pages != null && scan.Pages[0].Source == "本机 OCR" && scan.Count >= 3, "Scanned PDF OCR failed: " + scan.Error);
                Console.WriteLine("PASS  Image-only PDF local numeric OCR");
            }
            finally { desk.Window.Close(); }
        }
    }
}
