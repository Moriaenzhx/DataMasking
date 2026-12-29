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

namespace dataMasking
{
    internal static class ExcelChecks
    {
        private static readonly CancellationToken None = CancellationToken.None;
        private static void Check(bool value, string why) { Checks.Check(value, why); }

        // Synthetic OOXML with shared rich text, a cached and an uncached formula, hidden
        // data, an unused string, an external target and private metadata outside the cells.
        private static byte[] Fixture()
        {
            const string sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            const string office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            const string rels = "http://schemas.openxmlformats.org/package/2006/relationships";
            using (var stream = new MemoryStream())
            {
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
                {
                    Action<string, string> add = (name, xml) => OfficeXml.Put(zip, name, XElement.Parse(xml));
                    add("_rels/.rels", "<Relationships xmlns='" + rels + "'><Relationship Id='book' Type='" + office +
                        "/officeDocument' Target='xl/workbook.xml'/></Relationships>");
                    add("xl/workbook.xml", "<workbook xmlns='" + sheet + "' xmlns:r='" + office + "'><sheets>" +
                        "<sheet name='备货清单' sheetId='1' r:id='s1'/><sheet name='批次2026' sheetId='2' state='veryHidden' r:id='s2'/>" +
                        "<sheet name='批次2025' sheetId='3' state='hidden' r:id='s3'/></sheets>" +
                        "<definedNames><definedName name='旧记录'>67652991</definedName></definedNames></workbook>");
                    add("xl/_rels/workbook.xml.rels", "<Relationships xmlns='" + rels + "'>" +
                        String.Concat(Enumerable.Range(1, 3).Select(n => "<Relationship Type='" + office + "/worksheet' Id='s" +
                            n + "' Target='worksheets/sheet" + n + ".xml'/>")) +
                        "<Relationship Type='" + office + "/sharedStrings' Id='str' Target='sharedStrings.xml'/>" +
                        "<Relationship Type='" + office + "/styles' Id='fmt' Target='styles.xml'/>" +
                        "<Relationship Type='" + office + "/externalLink' TargetMode='External' Id='out' Target='https://example.org/67652991'/>" +
                        "</Relationships>");
                    add("xl/sharedStrings.xml", "<sst xmlns='" + sheet + "'><si><r><t>林</t></r><r><t>小星</t></r></si>" +
                        "<si><t>GH-07152</t></si><si><t>私密备注67652991</t></si></sst>");
                    add("xl/styles.xml", "<styleSheet xmlns='" + sheet + "'><numFmts count='1'>" +
                        "<numFmt numFmtId='164' formatCode='0&quot;67652991&quot;'/></numFmts><cellXfs count='5'>" +
                        "<xf numFmtId='0'/><xf numFmtId='10'/><xf numFmtId='14'/><xf numFmtId='4'/><xf numFmtId='164'/></cellXfs></styleSheet>");
                    add("xl/worksheets/sheet1.xml", "<worksheet xmlns='" + sheet + "'><cols><col min='7' max='7' width='13' hidden='1'/></cols>" +
                        "<sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>温室备货单 · 虚构样本</t></is></c></row>" +
                        "<row r='2'><c r='A2' t='s'><v>0</v></c><c r='B2' t='s'><v>1</v></c>" +
                        "<c r='C2' s='3'><v>-35812.64</v></c><c r='D2' s='1'><v>0.974</v></c><c r='E2' s='2'><v>45292</v></c>" +
                        "<c r='F2' t='b'><v>1</v></c><c r='G2' s='4'><v>5112244</v></c></row>" +
                        "<row r='3' hidden='1'><c r='A3' t='inlineStr'><is><t>仓库 ７３ 号</t></is></c><c r='B3'><v>73410087</v></c>" +
                        "<c r='C3'><f>67652991+1</f><v>67652992</v></c><c r='D3'><f>67652991+2</f></c></row>" +
                        "<row r='5'><c r='AA5' t='inlineStr'><is><t>009812440015887231</t></is></c></row></sheetData>" +
                        "<mergeCells count='1'><mergeCell ref='A1:D1'/></mergeCells><headerFooter><oddHeader>67652991</oddHeader></headerFooter></worksheet>");
                    add("xl/worksheets/sheet2.xml", "<worksheet xmlns='" + sheet + "'><sheetData><row r='1'>" +
                        "<c r='A1' t='s'><v>1</v></c><c r='B1'><v>75189721</v></c></row></sheetData></worksheet>");
                    add("xl/worksheets/sheet3.xml", "<worksheet xmlns='" + sheet + "'><sheetData/></worksheet>");
                    add("docProps/core.xml", "<private>67652991</private>");
                    add("xl/comments1.xml", "<private>67652991</private>");
                    zip.CreateEntry("xl/vbaProject.bin");
                }
                return stream.ToArray();
            }
        }

        private static string At(TextResult data, string address)
        {
            return data.Sheets[0].Cells.Single(c => c.Address == address).After;
        }

        private static void VerifyOutput(TextResult text)
        {
            Check(At(text, "B2") == "GH-*****" && At(text, "A2") == "***" && At(text, "A3") == "仓库 ** 号" &&
                At(text, "C2") == "-**,***.**" && At(text, "D2") == "**.**%" && At(text, "E2") == "****-**-**" &&
                At(text, "F2") == "TRUE" && At(text, "AA5") == new string('*', 18), "Excel mixed values or coordinates changed.");
            Check(At(text, "C3") == "********" && !text.Sheets[0].Cells.Any(c => c.Address == "D3" && c.After.Length > 0),
                "A formula was evaluated or the cached value was lost.");
            Check(text.Sheets[0].Cells.Count(c => c.Hidden) == 4, "Hidden cells were not marked for review.");
            Check(text.Sheets[1].OutputName == "批次××××" && text.Sheets[2].OutputName == "批次×××× (2)" &&
                text.Sheets[1].State == "veryHidden" && text.Sheets[2].State == "hidden", "Hidden sheet naming or state failed.");
            using (var zip = new ZipArchive(new MemoryStream(text.Content), ZipArchiveMode.Read))
            {
                Check(zip.Entries.Count == 8 && zip.GetEntry("xl/sharedStrings.xml") == null, "Unexpected Excel package parts.");
                foreach (var entry in zip.Entries)
                using (var reader = new StreamReader(entry.Open()))
                {
                    string xml = reader.ReadToEnd();
                    Check(!new[] { "67652991", "67652992", "07152", "35812", "75189721", "73410087", "5112244",
                        "009812440015887231", "小星", "2026", "2025", "example.org" }.Any(xml.Contains), "Excel source remained in " + entry.FullName);
                    var root = XElement.Parse(xml);
                    Check(!root.Descendants().Any(e => e.Name.LocalName == "f"), "A working formula remained.");
                    if (entry.FullName.EndsWith("sheet1.xml"))
                        Check(xml.Contains("A1:D1") && xml.Contains("hidden=\"1\""), "Merge or hidden layout was lost.");
                }
            }
            var reopened = TextMask.Process(text.Content, ".xlsx", new MaskRules(Method.Cover, false, "", ""), None);
            Check(reopened.Count == 0 && reopened.Sheets.Count == 3 && At(reopened, "AA5") == At(text, "AA5"),
                "The exported workbook could not be read back.");
        }

        private static async Task Updated(DocumentDesk desk)
        {
            for (int i = 0; i < 200 && desk.Busy; i++) await Task.Delay(25);
            Check(!desk.Busy, "Excel preview update timed out.");
        }

        internal static async Task Run(Workbench main, string work)
        {
            foreach (string ext in new[] { ".xlsx", ".XLS", ".xlsb", ".XlsM", ".xltx", ".xlt", ".xltm" })
                Check(DocumentItem.Supports("文件" + ext) && new DocumentItem("文件" + ext).OutputType == ".xlsx", "Import filter missing " + ext);
            string path = Path.Combine(work, "温室备货单.xlsm");
            string invalid = Path.Combine(work, "损坏.xlsx"), other = Path.Combine(work, "门店库存.txt");
            byte[] source = Fixture();
            File.WriteAllBytes(path, source);
            File.WriteAllText(invalid, "this is not a workbook");
            File.WriteAllText(other, "林小星 7406", Encoding.UTF8);
            var keywords = TextMask.Process(source, ".xlsm", new MaskRules(Method.Substitute, false, "=1+2", "林小星"), None);
            Check(keywords.Count == 1 && At(keywords, "A2") == "=1+2" && At(keywords, "B2") == "GH-07152", "Excel keyword-only mode failed.");
            var again = TextMask.Process(keywords.Content, ".xlsx", new MaskRules(Method.Cover, false, "", ""), None);
            Check(At(again, "A2") == "=1+2" && At(again, "D2") == "97.40%" && At(again, "E2") == "2024-01-01",
                "Literal replacement, number or date types failed on reopen.");
            await main.ImportFileAsync(path);
            var desk = main.Documents;
            Window window = desk.Window;
            window.ShowInTaskbar = false; window.Left = -20000; window.Top = -20000;
            try
            {
                var item = desk.Items.Single();
                Check(item.CanSave && item.IsExcel && item.Result.Sheets.Count == 3, "Excel import failed. " + item.Error);
                var tabs = (ComboBox)window.FindName("Worksheets");
                var rows = (ListBox)window.FindName("Cells");
                var changes = (CheckBox)window.FindName("ChangesOnly");
                var data = item.Result;
                Check(At(data, "A2") == "林小星" && At(data, "B2").StartsWith("GH-") && At(data, "B2") != "GH-07152",
                    "Default Excel mode altered names or missed digits.");
                Check(tabs.Items.Count == 3 && rows.Items.Count == data.Sheets[0].Cells.Count, "Worksheet preview list missing.");
                tabs.SelectedIndex = 1;
                Check(rows.Items.Count == 3 && ((CellPreview)rows.Items[0]).Address == "表名", "Hidden-sheet review failed.");
                tabs.SelectedIndex = 0;
                Check(data == item.Result, "Reviewing a different sheet rerolled the workbook.");
                rows.SelectedItem = data.Sheets[0].Cells.Single(c => c.Address == "A2");
                ((Button)window.FindName("MarkCell")).RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                await Updated(desk);
                Check(At(item.Result, "A2") == "***", "Adding an Excel cell as a keyword failed.");
                changes.IsChecked = true; changes.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                Check(rows.Items.Count == item.Result.Sheets[0].Changes && rows.Items.Cast<CellPreview>().All(c => c.Changed),
                    "The changed-cells filter is incorrect.");
                Checks.Snapshot(window, "excel");
                string target = Path.Combine(work, "单份.xlsx");
                await desk.ExportAsync(target, false);
                Check(File.ReadAllBytes(target).SequenceEqual(item.Result.Content), "Excel preview changed on single export.");
                var saved = TextMask.Process(File.ReadAllBytes(target), ".xlsx", new MaskRules(Method.Cover, false, "", ""), None);
                foreach (var cell in item.Result.Sheets[0].Cells)
                    Check(At(saved, cell.Address) == cell.After, "Exported cell differs from preview at " + cell.Address);
                await main.OpenBatchAsync(new[] { invalid, other });
                ((ListBox)window.FindName("Files")).SelectedIndex = 0;
                ((ComboBox)window.FindName("Mode")).SelectedIndex = (int)Method.Cover;
                await Updated(desk);
                VerifyOutput(item.Result);
                ((Button)window.FindName("ApplyAll")).RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                await Updated(desk);
                await desk.ExportAsync(work, true);
                Check(File.ReadAllBytes(item.Exported).SequenceEqual(item.Result.Content) && File.ReadAllBytes(path).SequenceEqual(source) &&
                    item.Exported.EndsWith(".xlsx") && !desk.Items[1].CanSave && desk.Items[1].Error != null &&
                    File.ReadAllText(desk.Items[2].Exported) == "*** ****", "Mixed batch export or source protection failed.");
                Console.WriteLine("PASS  Excel sheets, cell types, cache removal, hidden data, literal replacements, preview and mixed batch");
            }
            finally { window.Close(); }
        }
    }
}
