using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;

namespace dataMasking
{
    internal sealed class DocumentItem : INotifyPropertyChanged
    {
        internal const string Patterns = "*.pdf;*.docx;*.doc;*.rtf;" + ExcelFile.Patterns + ";*.txt;*.md;*.markdown;*.log;*.csv;*.tsv";
        internal const string Filter = "文档、表格与文本|" + Patterns +
            "|Excel 工作簿与模板|" + ExcelFile.Patterns + "|PDF 文档|*.pdf|Word 文档|*.docx;*.doc;*.rtf|文本和分隔表格|*.txt;*.md;*.markdown;*.log;*.csv;*.tsv";
        internal static bool Supports(string path)
        {
            return Patterns.Split(';').Contains("*" + Path.GetExtension(path), StringComparer.OrdinalIgnoreCase);
        }
        internal readonly string Input, Extension;
        internal MaskRules Rules = new MaskRules(Method.RandomDigits, true, "已隐藏", "");
        internal List<PageReview> Pages;
        internal TextResult Result;
        internal int PageIndex, SheetIndex;
        internal string Error, Exported;
        internal byte[] Data;
        private byte[] hash;
        internal bool IsPdf { get { return Extension == ".pdf"; } }
        internal bool IsExcel { get { return ExcelFile.Supports(Extension); } }
        internal string OutputType { get { return IsExcel ? ".xlsx" : Extension == ".doc" || Extension == ".rtf" ? ".docx" : Extension; } }
        internal int Count { get { return IsPdf ? (Pages == null ? 0 : Pages.Sum(p => p.Item.Fields.Count(f => f.Enabled))) :
            (Result == null ? 0 : Result.Count); } }
        internal bool CanSave { get { return Error == null && Count > 0 && (!IsPdf || !Pages.Any(p => p.NeedsReview)); } }
        public string Name { get { return Path.GetFileName(Input); } }
        public string Badge { get { return IsExcel ? "XLS" : OutputType == ".docx" ? "DOC" : Extension == ".markdown" ? "MD" : Extension.Substring(1).ToUpperInvariant(); } }
        public string Summary
        {
            get
            {
                if (Error != null) return "处理失败";
                if (Pages == null && Result == null) return "等待处理";
                if (Exported != null) return "已导出 · " + Path.GetFileName(Exported);
                int pending = IsPdf ? Pages.Count(p => p.NeedsReview) : 0;
                if (pending > 0) return pending + " 页待确认";
                return Count == 0 ? "没有命中项" : Count + " 处  ·  " + OutputType.TrimStart('.').ToUpperInvariant();
            }
        }
        public string Location { get { return Exported ?? Input; } }
        public event PropertyChangedEventHandler PropertyChanged;
        internal void Notify()
        {
            var changed = PropertyChanged;
            if (changed != null) changed(this, new PropertyChangedEventArgs(null));
        }

        internal DocumentItem(string path)
        {
            Input = Path.GetFullPath(path);
            Extension = Path.GetExtension(path).ToLowerInvariant();
        }
        internal async Task LoadAsync(Action<string> report, CancellationToken token)
        {
            if (!Supports(Input)) throw new InvalidDataException("暂不支持这种文档。");
            bool legacy = Extension == ".doc" || Extension == ".rtf";
            long limit = (IsPdf ? 128 : IsExcel || OutputType == ".docx" ? 64 : 16) * 1024L * 1024L;
            using (var input = File.OpenRead(Input))
            {
                if (input.Length > limit) throw new InvalidDataException("文件大于 " + limit / 1048576 + " MB，请拆分后再导入。");
                using (var sha = SHA256.Create()) hash = sha.ComputeHash(input);
                token.ThrowIfCancellationRequested();
                if (legacy) Data = await LegacyWord.ReadAsync(Input, token).ConfigureAwait(false);
                else
                {
                    input.Position = 0;
                    using (var reader = new BinaryReader(input)) Data = reader.ReadBytes((int)input.Length);
                }
            }
            if (IsPdf)
            {
                var settings = new ReviewSettings(true, Rules.Mode, Method.Cover, Rules.Replacement);
                Pages = await PdfPages.ScanAsync(Data, Input, settings, report, token).ConfigureAwait(false);
            }
            else Result = TextMask.Process(Data, Extension, Rules, token);
        }

        internal void ApplyPdfSettings(MaskRules rules, bool reroll)
        {
            if (Pages == null) return;
            using (var generator = new DigitAliases())
            {
                foreach (var page in Pages)
                {
                    var settings = page.Item.Settings;
                    page.Item.Settings = new ReviewSettings(settings.NumbersOnly, rules.Mode, settings.Words, rules.Replacement);
                    if (reroll)
                        foreach (var field in page.Item.Fields.Where(f => f.Kind == FieldKind.Number))
                            field.Alias = generator.Create(field.Original);
                }
            }
            Rules = rules; Exported = null;
        }

        internal void Save(string path, Action<string> report, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!CanSave) throw new InvalidOperationException("没有可导出的内容，或仍有 PDF 页面需要确认。");
            path = Path.GetFullPath(path);
            if (!String.Equals(Path.GetExtension(path), OutputType, StringComparison.OrdinalIgnoreCase))
                throw new IOException("请使用 " + OutputType + " 扩展名。");
            if (File.Exists(path) || String.Equals(path, Input, StringComparison.OrdinalIgnoreCase))
                throw new IOException("此名称已被使用，请换一个新文件名以保留原件。");
            using (var source = File.OpenRead(Input))
            {
                using (var sha = SHA256.Create())
                    if (!sha.ComputeHash(source).SequenceEqual(hash)) throw new IOException("原件已变更，请移除后重新导入。");
                string temp = Path.Combine(Path.GetDirectoryName(path), ".dataMasking-" + Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        if (IsPdf) PdfPages.Save(Data, Pages, output, report, token);
                        else output.Write(Result.Content, 0, Result.Content.Length);
                    }
                    token.ThrowIfCancellationRequested();
                    File.Move(temp, path);
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
        }
    }
}
