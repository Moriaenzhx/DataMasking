using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace dataMasking
{
    // Match user-visible values, never cell coordinates, shared-string indices or formula source.
    internal struct ExcelValue
    {
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static readonly Regex SimpleFormat = new Regex(@"^(?<group>#,##)?(?<int>0{1,15})(?:\.(?<frac>0{1,15}))?(?<percent>%)?$");
        internal string Before, After, Number, Format;
        internal bool Boolean;

        internal static ExcelValue Create(object value, string format, TextMask mask)
        {
            if (value is DateTimeOffset) value = ((DateTimeOffset)value).DateTime;
            if (value is DateTime)
            {
                var date = (DateTime)value;
                bool clock = date.Year < 1900 || (date.Date == new DateTime(1900, 1, 1) &&
                    !Regex.IsMatch(format ?? "", "[yd]", RegexOptions.IgnoreCase));
                return Calendar(date, clock, format, mask);
            }
            if (value is TimeSpan)
            {
                var duration = (TimeSpan)value;
                if (duration >= TimeSpan.Zero && duration.TotalDays < 1)
                    return Calendar(DateTime.MinValue.Add(duration), true, format, mask);
                value = duration.ToString("c", Invariant);
            }
            if (value is double || value is int || value is long || value is float || value is decimal)
                return Numeric(Convert.ToDouble(value, Invariant), format, mask);
            string text = value is bool ? ((bool)value ? "TRUE" : "FALSE") : Convert.ToString(value, Invariant);
            string result = mask.Apply(text, TextMask.PreviewLength);
            return new ExcelValue { Before = text, After = result, Boolean = value is bool && text == result };
        }

        private static ExcelValue Calendar(DateTime date, bool clock, string format, TextMask mask)
        {
            bool includeTime = clock || date.TimeOfDay != TimeSpan.Zero || Regex.IsMatch(format ?? "", "[hs]", RegexOptions.IgnoreCase);
            string pattern = clock ? "HH:mm:ss" : includeTime ? "yyyy-MM-dd HH:mm:ss" : "yyyy-MM-dd";
            if (date.Millisecond != 0) pattern += ".fff";
            string before = date.ToString(pattern, Invariant);
            string after = mask.Apply(before, TextMask.PreviewLength);
            var cell = new ExcelValue { Before = before, After = after };
            DateTime parsed;
            if (DateTime.TryParseExact(after, pattern, Invariant, DateTimeStyles.NoCurrentDateDefault, out parsed)
                && (clock || parsed.Year >= 1900))
            {
                double serial = clock ? parsed.TimeOfDay.TotalDays : parsed.ToOADate();
                if (!clock && parsed < new DateTime(1900, 3, 1)) serial--;
                cell.Number = serial.ToString("R", Invariant);
                cell.Format = pattern.ToLowerInvariant().Replace("fff", "000");
            }
            return cell;
        }

        private static ExcelValue Numeric(double value, string format, TextMask mask)
        {
            // Derive a safe numeric format. A custom Excel format may itself contain private literal text.
            var match = SimpleFormat.Match(format ?? "");
            bool percent = match.Groups["percent"].Success;
            string number = (percent ? value * 100 : value).ToString("G15", Invariant);
            bool scientific = number.Contains("E");
            bool negative = number.StartsWith("-", StringComparison.Ordinal);
            if (!scientific && match.Success)
            {
                var parts = number.TrimStart('-').Split('.');
                int places = match.Groups["frac"].Length;
                string fraction = (parts.Length == 2 ? parts[1] : "").PadRight(places, '0');
                string whole = parts[0].PadLeft(match.Groups["int"].Length, '0');
                if (match.Groups["group"].Success)
                    for (int i = whole.Length - 3; i > 0; i -= 3) whole = whole.Insert(i, ",");
                number = (negative ? "-" : "") + whole + (fraction.Length == 0 ? "" : "." + fraction);
            }
            string before = number + (percent ? "%" : "");
            string after = mask.Apply(before, TextMask.PreviewLength);
            var cell = new ExcelValue { Before = before, After = after };
            if (before == after)
            {
                cell.Number = value.ToString("R", Invariant);
                if (match.Success) cell.Format = format;
                return cell;
            }
            // A replacement beginning with '=' must remain literal text, never a formula.
            if (!mask.RandomNumbers || scientific || percent && !after.EndsWith("%", StringComparison.Ordinal)) return cell;
            string digits = (percent ? after.Substring(0, after.Length - 1) : after).Replace(",", "");
            double parsed;
            if (!Double.TryParse(digits, NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign, Invariant, out parsed))
                return cell;
            cell.Number = percent ? (parsed / 100).ToString("R", Invariant) : digits;
            var fields = digits.TrimStart('-').Split('.');
            int zeros = fields[0][0] == '0' ? fields[0].Length : 1;
            if (match.Success || zeros > 1 || percent || fields.Length == 2)
                cell.Format = (match.Groups["group"].Success ? "#,##" : "") + new string('0', zeros) +
                    (fields.Length == 2 ? "." + new string('0', fields[1].Length) : "") + (percent ? "%" : "");
            return cell;
        }
    }
}
