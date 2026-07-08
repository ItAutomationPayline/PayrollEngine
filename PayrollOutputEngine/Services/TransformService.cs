using System;
using System.Linq;
using System.Text.RegularExpressions;
using PayrollOutputEngine.Models;

namespace PayrollOutputEngine.Services
{
    public static class TransformService
    {
        public static string Apply(TransformType transform, string value, string param, LookupService lookups)
        {
            value = value ?? "";

            // Normalize incoming text once: Excel payroll data frequently carries non-breaking
            // spaces (\u00A0) and stray whitespace that would otherwise break RegexValidate
            // (PAN/Aadhaar), MapValues, and Lookup key matching. Stripping here means a single
            // transform per column is enough in the common case.
            value = value.Replace('\u00A0', ' ').Trim();

            switch (transform)
            {
                case TransformType.None:
                    return value;

                case TransformType.Trim:
                    return value.Trim();

                case TransformType.Uppercase:
                    return value.ToUpper();

                case TransformType.Lowercase:
                    return value.ToLower();

                case TransformType.CapitalizeWords:
                    return CapitalizeWords(value);

                case TransformType.RegexReplace:
                    return ApplyRegexReplace(value, param);

                case TransformType.RegexValidate:
                    return ApplyRegexValidate(value, param);

                case TransformType.MapValues:
                    return ApplyMapValues(value, param);

                case TransformType.Lookup:
                    return lookups != null ? lookups.Resolve(param, value) : value;

                case TransformType.NormalizeBankName:
                    return Normalizer.BankName(value);

                case TransformType.IsPresent:
                    return ApplyIsPresent(value, param);

                case TransformType.DateFormat:
                    return ApplyDateFormat(value, param);

                case TransformType.AmountFormat:
                    return ApplyAmountFormat(value, param);

                default:
                    return value;
            }
        }

        /// <summary>
        /// Normalizes any recognized date input to a target format (default "yyyy-MM-dd").
        /// Optional param overrides the OUTPUT format, e.g. "dd-MM-yyyy".
        /// True DateTime/serial cells are pre-converted to ISO upstream (OutputBuilder.ReadCell);
        /// here we additionally parse string dates. Ambiguous numeric strings are read DAY-FIRST
        /// (Indian payroll convention: 03/09/1982 = 3 September 1982). Unparseable input is
        /// returned unchanged so nothing is silently lost.
        /// </summary>
        private static string ApplyDateFormat(string value, string param)
        {
            if (string.IsNullOrWhiteSpace(value)) return "";

            string outFmt = string.IsNullOrWhiteSpace(param) ? "yyyy-MM-dd" : param.Trim();
            string v = value.Trim();

            // Accepted input patterns, tried in order. Day-first variants precede month-first
            // so that ambiguous values resolve the Indian way.
            string[] formats =
            {
                "yyyy-MM-dd", "yyyy/MM/dd", "yyyy.MM.dd",
                "dd/MM/yyyy", "d/M/yyyy",
                "dd-MM-yyyy", "d-M-yyyy",
                "dd.MM.yyyy", "d.M.yyyy",
                "dd/MM/yy", "d/M/yy",
                "dd-MM-yy", "d-M-yy",
                "dd-MMM-yyyy", "d-MMM-yyyy", "dd MMM yyyy", "d MMM yyyy",
                "dd-MMMM-yyyy", "dd MMMM yyyy",
                "MM/dd/yyyy", "M/d/yyyy"   // last-resort month-first
            };

            if (DateTime.TryParseExact(v, formats,
                    System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out DateTime parsed))
            {
                return parsed.ToString(outFmt, System.Globalization.CultureInfo.InvariantCulture);
            }

            // Fallback: let .NET try a general parse (handles ISO with time, etc.).
            if (DateTime.TryParse(v, System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out DateTime loose))
            {
                return loose.ToString(outFmt, System.Globalization.CultureInfo.InvariantCulture);
            }

            return value; // unrecognized - leave as-is
        }

        /// <summary>
        /// Normalizes a monetary value to a fixed 2-decimal number string (e.g. "1234.50").
        /// Strips currency symbols ($, £, €, ₹), the words "Rs"/"INR"/"USD", thousands separators,
        /// whitespace (including non-breaking spaces), and surrounding parentheses (treated as a
        /// negative, accounting style). Rounds to 2 decimals (away-from-zero). Blank input -> "0.00".
        /// Unparseable input also -> "0.00" so the output column is always a clean number.
        /// Optional param overrides the number of decimal places (e.g. "0" or "3"); default 2.
        /// </summary>
        private static string ApplyAmountFormat(string value, string param)
        {
            int decimals = 2;
            if (!string.IsNullOrWhiteSpace(param) && int.TryParse(param.Trim(), out int dp) && dp >= 0 && dp <= 10)
                decimals = dp;

            string zero = (0d).ToString("F" + decimals, System.Globalization.CultureInfo.InvariantCulture);

            if (string.IsNullOrWhiteSpace(value))
                return zero;

            string v = value.Replace('\u00A0', ' ').Trim();

            // Accounting-style negatives: (1,234.50) means -1234.50
            bool negative = false;
            if (v.StartsWith("(") && v.EndsWith(")"))
            {
                negative = true;
                v = v.Substring(1, v.Length - 2);
            }
            if (v.Contains("-")) negative = true;

            // Remove currency words then everything except digits and the decimal point.
            v = Regex.Replace(v, @"(?i)\b(rs|inr|usd)\b", "");
            v = Regex.Replace(v, @"[^0-9.]", "");

            // Guard against multiple dots (e.g. "1.234.50"): keep the LAST dot as the decimal point.
            int lastDot = v.LastIndexOf('.');
            if (lastDot >= 0)
            {
                string intPart = v.Substring(0, lastDot).Replace(".", "");
                string fracPart = v.Substring(lastDot + 1);
                v = intPart + "." + fracPart;
            }

            if (string.IsNullOrEmpty(v) || v == ".")
                return zero;

            if (!double.TryParse(v, System.Globalization.NumberStyles.Any,
                    System.Globalization.CultureInfo.InvariantCulture, out double amount))
                return zero;

            if (negative) amount = -Math.Abs(amount);

            amount = Math.Round(amount, decimals, MidpointRounding.AwayFromZero);
            return amount.ToString("F" + decimals, System.Globalization.CultureInfo.InvariantCulture);
        }

        /// <summary>param format: "valueIfPresent:valueIfBlank", e.g. "Yes:No". Defaults to "Yes:No".</summary>
        private static string ApplyIsPresent(string value, string param)
        {
            string yes = "Yes", no = "No";
            if (!string.IsNullOrEmpty(param))
            {
                var parts = param.Split(new[] { ':' }, 2);
                if (parts.Length >= 1 && parts[0].Length > 0) yes = parts[0].Trim();
                if (parts.Length == 2) no = parts[1].Trim();
            }
            return string.IsNullOrWhiteSpace(value) ? no : yes;
        }

        private static string CapitalizeWords(string value)
        {
            string clean = Regex.Replace(value, "[^a-zA-Z ]", "");
            var words = clean.Split(' ')
                .Where(w => w.Length > 0)
                .Select(w => char.ToUpper(w[0]) + w.Substring(1).ToLower());
            return string.Join(" ", words);
        }

        /// <summary>param format: "pattern=>replacement"</summary>
        private static string ApplyRegexReplace(string value, string param)
        {
            if (string.IsNullOrEmpty(param)) return value;
            var parts = param.Split(new[] { "=>" }, 2, StringSplitOptions.None);
            if (parts.Length != 2) return value;

            try { return Regex.Replace(value, parts[0], parts[1]); }
            catch { return value; }
        }

        /// <summary>param format: "pattern=>fallbackIfInvalid" (fallback may be empty, e.g. "^[A-Z]{5}[0-9]{4}[A-Z]$=>PANNOTAVBL")</summary>
        private static string ApplyRegexValidate(string value, string param)
        {
            if (string.IsNullOrEmpty(param)) return value;
            var parts = param.Split(new[] { "=>" }, 2, StringSplitOptions.None);
            string pattern = parts[0];
            string fallback = parts.Length > 1 ? parts[1] : "";

            try { return Regex.IsMatch(value, pattern) ? value : fallback; }
            catch { return value; }
        }

        /// <summary>param format: "key1:val1;key2:val2;DEFAULT:val0" — keys compared after ShrinkString.</summary>
        private static string ApplyMapValues(string value, string param)
        {
            if (string.IsNullOrEmpty(param)) return value;

            string shrunk = SheetUtils.ShrinkString(value);
            string defaultValue = null;
            bool hasDefault = false;

            foreach (var pair in param.Split(';'))
            {
                var kv = pair.Split(new[] { ':' }, 2);
                if (kv.Length != 2) continue;

                string key = kv[0].Trim();
                string val = kv[1].Trim();

                if (key.Equals("DEFAULT", StringComparison.OrdinalIgnoreCase))
                {
                    defaultValue = val;
                    hasDefault = true;
                    continue;
                }

                if (SheetUtils.ShrinkString(key) == shrunk)
                    return val;
            }

            return hasDefault ? defaultValue : value;
        }
    }
}
