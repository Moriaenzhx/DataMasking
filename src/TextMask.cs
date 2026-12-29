using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace dataMasking
{
    internal sealed class MaskRules
    {
        internal readonly Method Mode;
        internal readonly bool Numbers;
        internal readonly string Replacement, Keywords;
        internal MaskRules(Method mode, bool numbers, string replacement, string keywords)
        {
            Mode = mode;
            Numbers = numbers;
            Replacement = replacement.Trim();
            Keywords = keywords;
        }
    }

    internal sealed class TextResult
    {
        internal byte[] Content;
        internal string Before, After, Description;
        internal int Count;
        internal List<TextMark> Marks;
        internal List<SheetPreview> Sheets;
    }

    internal sealed class TextMark
    {
        internal int Start, Length;
    }

    // Work with actual character data. Do not replace XML markup, CSV separators or format identifiers.
    internal sealed class TextMask : IDisposable
    {
        internal const int PreviewLength = 60000;
        private readonly MaskRules rules;
        private readonly Regex words;
        private readonly DigitAliases aliases = new DigitAliases();
        private readonly CancellationToken token;
        internal int Count { get; private set; }
        internal bool RandomNumbers { get { return rules.Numbers && rules.Mode == Method.RandomDigits; } }
        internal readonly List<TextMark> Marks = new List<TextMark>();
        private static readonly Regex Values = new Regex(
            @"(?<!\d)(?:[0-9]{4}[-./年][0-9]{1,2}[-./月][0-9]{1,2}|[0-9]{1,2}:[0-9]{2}(?::[0-9]{2})?)(?!\d)|\d+(?:[.,，．]\d+)*",
            RegexOptions.Compiled);
        internal TextMask(MaskRules options, CancellationToken cancel)
        {
            rules = options;
            token = cancel;
            var terms = rules.Keywords.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(t => t.Trim()).Where(t => t.Length != 0).Distinct().OrderByDescending(t => t.Length).ToList();
            if (terms.Count > 0)
                words = new Regex(String.Join("|", terms.Select(Regex.Escape)), RegexOptions.None, TimeSpan.FromSeconds(3));
            if (rules.Mode == Method.Substitute && rules.Replacement.Length == 0)
                throw new InvalidDataException("请填写替换文字。");
        }

        private string Change(string value, bool keyword)
        {
            token.ThrowIfCancellationRequested();
            string next;
            if (rules.Mode == Method.Substitute) next = rules.Replacement;
            else if (keyword) next = new string('*', value.Length);
            else
            {
                var chars = value.ToCharArray();
                string alias = rules.Mode == Method.RandomDigits ? aliases.Create(value) : null;
                for (int i = 0; i < chars.Length; i++)
                    if (Char.IsDigit(chars[i])) chars[i] = alias == null ? '*' : alias[i];
                next = new string(chars);
            }
            if (value == next) throw new InvalidDataException("替换文字与命中内容相同，请修改替换文字。");
            Count++;
            return next;
        }

        // Give explicit phrases priority, even when they contain a number.
        internal string Apply(string input, int previewStart = 0, Action<int, int, string> change = null)
        {
            token.ThrowIfCancellationRequested();
            if (String.IsNullOrEmpty(input)) return input;
            var result = new StringBuilder(input.Length);
            int cursor = 0;
            Action<Match, bool> emit = (hit, keyword) =>
            {
                string value = Change(hit.Value, keyword);
                result.Append(input, cursor, hit.Index - cursor);
                if (previewStart + result.Length + value.Length <= PreviewLength)
                    Marks.Add(new TextMark { Start = previewStart + result.Length, Length = value.Length });
                result.Append(value);
                if (change != null) change(hit.Index, hit.Length, value);
                cursor = hit.Index + hit.Length;
            };
            Match term = words == null ? null : words.Match(input);
            while (true)
            {
                int end = term != null && term.Success ? term.Index : input.Length;
                if (rules.Numbers && end > cursor)
                {
                    for (Match number = Values.Match(input, cursor, end - cursor); number.Success; number = number.NextMatch())
                        emit(number, false);
                }
                if (end == input.Length) break;
                emit(term, true);
                term = term.NextMatch();
            }
            return result.Append(input, cursor, input.Length - cursor).ToString();
        }

        private string Delimited(string input, char sep)
        {
            var output = new StringBuilder(input.Length);
            int i = 0;
            while (i < input.Length)
            {
                int start = i;
                bool quoted = input[i] == '"';
                if (quoted)
                {
                    i++;
                    while (true)
                    {
                        int quote = input.IndexOf('"', i);
                        if (quote < 0) throw new InvalidDataException("缺少 CSV 或 TSV 字段的结束引号。");
                        i = quote + 1;
                        if (i == input.Length || input[i] != '"') break;
                        i++;
                    }
                    if (i < input.Length && input[i] != sep && input[i] != '\r' && input[i] != '\n')
                        throw new InvalidDataException("分隔符或引号格式有误，请检查表格。");
                }
                else while (i < input.Length && input[i] != sep && input[i] != '\r' && input[i] != '\n') i++;
                string field = quoted ? input.Substring(start + 1, i - start - 2).Replace("\"\"", "\"") :
                    input.Substring(start, i - start);
                int first = Marks.Count;
                string value = Apply(field, output.Length);
                if (quoted || value.IndexOf(sep) >= 0 || value.Contains("\""))
                {
                    // Account for opening and doubled quotes in the actual exported CSV.
                    int read = 0, shift = 1;
                    for (int mark = first; mark < Marks.Count; mark++)
                    {
                        var range = Marks[mark];
                        int from = range.Start - output.Length;
                        while (read < from) if (value[read++] == '"') shift++;
                        range.Start += shift;
                        int extra = 0;
                        while (read < from + range.Length) if (value[read++] == '"') extra++;
                        range.Length += extra;
                        shift += extra;
                    }
                    output.Append('"').Append(value.Replace("\"", "\"\"")).Append('"');
                }
                else output.Append(value);
                if (i < input.Length) output.Append(input[i++]);
            }
            return output.ToString();
        }

        private static Encoding Detect(byte[] bytes, out int offset)
        {
            foreach (var encoding in new Encoding[] { new UTF32Encoding(false, true, true), new UTF32Encoding(true, true, true),
                new UTF8Encoding(true, true), new UnicodeEncoding(false, true, true), new UnicodeEncoding(true, true, true) })
            {
                var bom = encoding.GetPreamble();
                if (bytes.Take(bom.Length).SequenceEqual(bom)) { offset = bom.Length; return encoding; }
            }
            offset = 0;
            var utf8 = new UTF8Encoding(false, true);
            try { utf8.GetCharCount(bytes); return utf8; }
            catch (DecoderFallbackException)
            {
                return Encoding.GetEncoding(936, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
            }
        }

        internal static string Preview(string value)
        {
            return value.Length <= PreviewLength ? value : value.Substring(0, PreviewLength) + "\r\n…（仅显示前 6 万字，导出包含全文）";
        }

        internal static TextResult Process(byte[] bytes, string extension, MaskRules rules, CancellationToken token)
        {
            using (var mask = new TextMask(rules, token))
            {
                if (ExcelFile.Supports(extension))
                    return ExcelFile.Process(bytes, mask, token);
                if (extension == ".docx" || extension == ".doc" || extension == ".rtf")
                    return WordFile.Process(bytes, mask, token);
                int offset;
                var encoding = Detect(bytes, out offset);
                string text = encoding.GetString(bytes, offset, bytes.Length - offset);
                if (text.Contains("\0")) throw new InvalidDataException("检测到二进制内容，请使用带 BOM 的 Unicode 或 UTF-8 文本。");
                string result = extension == ".csv" || extension == ".tsv" ?
                    mask.Delimited(text, extension == ".csv" ? ',' : '\t') : mask.Apply(text);
                using (var stream = new MemoryStream())
                {
                    stream.Write(bytes, 0, offset);
                    var data = encoding.GetBytes(result);
                    stream.Write(data, 0, data.Length);
                    return new TextResult { Content = stream.ToArray(), Count = mask.Count, Marks = mask.Marks,
                        Before = Preview(text), After = Preview(result), Description = encoding.WebName.ToUpperInvariant() + "  ·  保留编码与换行" };
                }
            }
        }
        public void Dispose() { aliases.Dispose(); }
    }
}
