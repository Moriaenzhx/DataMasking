using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelDataReader;
using ExcelDataReader.Exceptions;

namespace dataMasking
{
    internal sealed class CellPreview
    {
        public string Address { get; set; }
        public bool Hidden { get; set; }
        public string Location { get { return Hidden ? Address + "  ·  隐藏" : Address; } }
        public string Before { get; set; }
        public string After { get; set; }
        public bool Changed { get { return Before != After; } }
    }

    internal sealed class SheetPreview
    {
        internal string Name, OutputName, State;
        internal readonly List<CellPreview> Cells = new List<CellPreview>();
        internal int Changes;
        internal void Add(string address, string before, string after, bool hidden = false)
        {
            var cell = new CellPreview { Address = address, Before = before, After = after, Hidden = hidden };
            Cells.Add(cell);
            if (cell.Changed) Changes++;
        }
        public override string ToString() { return (State == "visible" ? "" : "〔隐藏〕") + Name; }
    }

    internal sealed class ExcelFile
    {
        internal const string Patterns = "*.xlsx;*.xls;*.xlsm;*.xlsb;*.xltx;*.xltm;*.xlt";
        private static readonly HashSet<string> Types = new HashSet<string>(Patterns.Split(';').Select(p => p.Substring(1)),
            StringComparer.OrdinalIgnoreCase);
        internal static bool Supports(string extension) { return Types.Contains(extension); }

        private readonly List<SheetPreview> sheets = new List<SheetPreview>();
        private readonly HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly TextMask mask;
        private readonly CancellationToken token;
        private long scanned;
        private int cellCount, characterCount;

        private ExcelFile(TextMask mask, CancellationToken token) { this.mask = mask; this.token = token; }

        internal static TextResult Process(byte[] bytes, TextMask mask, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                using (var input = new MemoryStream(bytes, false))
                {
                    if (bytes.Length > 1 && bytes[0] == 'P' && bytes[1] == 'K')
                    {
                        using (var zip = new ZipArchive(input, ZipArchiveMode.Read, true))
                        {
                            if (zip.Entries.Sum(e => e.Length) > 192L * 1024 * 1024)
                                throw new InvalidDataException("Excel 解压后超过 192 MB，请拆分后导入。");
                        }
                        input.Position = 0;
                    }
                    using (var reader = ExcelReaderFactory.CreateReader(input))
                        return new ExcelFile(mask, token).Convert(reader);
                }
            }
            catch (InvalidPasswordException) { throw new InvalidDataException("Excel 文件受密码保护，请先另存为未加密的副本。"); }
            catch (ExcelReaderException) { throw new InvalidDataException("无法解析工作簿，请检查文件格式，或在 Excel 中另存为 XLSX 后重试。"); }
        }

        private TextResult Convert(IExcelDataReader reader)
        {
            if (reader.ResultsCount == 0) throw new InvalidDataException("工作簿中没有可读取的工作表。");
            using (var output = new MemoryStream())
            {
                using (var writer = new ExcelWriter(output))
                {
                    do
                    {
                        token.ThrowIfCancellationRequested();
                        if (sheets.Count >= 512 || reader.FieldCount > 16384 || reader.RowCount > 1048576)
                            throw new InvalidDataException("工作表过多或超出 XLSX 行列范围，请拆分后导入。");
                        var sheet = new SheetPreview { Name = reader.Name, OutputName = TabName(reader.Name),
                            State = reader.VisibleState == "veryhidden" ? "veryHidden" :
                                reader.VisibleState == "hidden" ? "hidden" : "visible" };
                        if (sheet.OutputName != sheet.Name) sheet.Add("表名", sheet.Name, sheet.OutputName);
                        sheets.Add(sheet);
                        var widths = Enumerable.Range(0, reader.FieldCount).Select(reader.GetColumnWidth).ToArray();
                        writer.BeginSheet(sheets.Count, widths);
                        while (reader.Read())
                        {
                            token.ThrowIfCancellationRequested();
                            scanned += reader.FieldCount;
                            if (scanned > 50000000)
                                throw new InvalidDataException("工作表范围过大，请清理多余的空行空列或拆分后导入。");
                            writer.BeginRow(reader.Depth + 1, reader.RowHeight);
                            for (int col = 0; col < reader.FieldCount; col++)
                            {
                                object value = reader.GetValue(col);
                                if (value == null)
                                {
                                    var error = reader.GetCellError(col);
                                    if (!error.HasValue) continue;
                                    value = ErrorText(error.Value);
                                }
                                if (++cellCount > 500000)
                                    throw new InvalidDataException("单个工作簿最多处理 50 万个非空单元格，请拆分后导入。");
                                string address = ExcelWriter.Address(col, reader.Depth);
                                var cell = ExcelValue.Create(value, reader.GetNumberFormatString(col), mask);
                                characterCount += cell.Before.Length + cell.After.Length;
                                if (characterCount > 32000000 || cell.After.Length > 32767)
                                    throw new InvalidDataException("工作簿内容过多或替换后单元格超过 32767 字，请拆分文件或缩短替换文字。");
                                sheet.Add(address, cell.Before, cell.After, reader.RowHeight == 0 || widths[col] == 0);
                                writer.WriteCell(address, cell);
                            }
                            writer.EndRow();
                        }
                        writer.EndSheet(reader.MergeCells);
                    } while (reader.NextResult());
                    if (sheets.All(s => s.State != "visible"))
                        throw new InvalidDataException("工作簿中没有可见的工作表，请先在 Excel 中取消隐藏。");
                    writer.Finish(sheets);
                }
                int hidden = sheets.Count(s => s.State != "visible");
                return new TextResult { Content = output.ToArray(), Count = mask.Count, Sheets = sheets,
                    Description = sheets.Count + " 张工作表" + (hidden == 0 ? "" : "（含 " + hidden + " 张隐藏表）") +
                        "  ·  " + cellCount.ToString("N0", CultureInfo.InvariantCulture) + " 个单元格  ·  导出 XLSX" };
            }
        }

        private static string ErrorText(CellError error)
        {
            switch (error)
            {
                case CellError.DIV0: return "#DIV/0!";
                case CellError.NA: return "#N/A";
                case CellError.NAME: return "#NAME?";
                case CellError.GETTING_DATA: return "#GETTING_DATA";
                default: return "#" + error + "!";
            }
        }

        private static string Shorten(string name, int limit)
        {
            if (name.Length > limit) name = name.Substring(0, Char.IsHighSurrogate(name[limit - 1]) ? limit - 1 : limit);
            return name.Trim('\'');
        }

        private string TabName(string original)
        {
            string name = mask.Apply(original ?? "", TextMask.PreviewLength);
            name = Regex.Replace(name, @"[\\/*?:\[\]\p{Cc}]", "×").Trim('\'');
            if (String.IsNullOrWhiteSpace(name) || name.Equals("History", StringComparison.OrdinalIgnoreCase)) name = "工作表";
            string result = Shorten(name, 31);
            for (int n = 2; !names.Add(result); n++)
            {
                string suffix = " (" + n.ToString(CultureInfo.InvariantCulture) + ")";
                result = Shorten(name, 31 - suffix.Length) + suffix;
            }
            return result;
        }
    }
}
