using System;
using System.Collections.Generic;
using OfficeOpenXml;

namespace PayrollOutputEngine.Services
{
    public static class SheetUtils
    {
        public static string ShrinkString(string input)
        {
            if (input == null) return "";
            return input.ToLower().Trim().Replace(" ", "");
        }

        public static int GetSheetNumber(ExcelPackage package, string worksheetName)
        {
            string target = ShrinkString(worksheetName);
            int count = package.Workbook.Worksheets.Count;
            for (int i = 0; i < count; i++)
            {
                if (ShrinkString(package.Workbook.Worksheets[i].Name) == target)
                    return i;
            }
            return -1;
        }

        public static ExcelWorksheet GetSheet(ExcelPackage package, string worksheetName)
        {
            if (string.IsNullOrWhiteSpace(worksheetName)) return null;
            int idx = GetSheetNumber(package, worksheetName);
            return idx >= 0 ? package.Workbook.Worksheets[idx] : null;
        }

        /// <summary>Builds a shrunk-header -> column-number map for row 1 of the given sheet.</summary>
        public static Dictionary<string, int> BuildHeaderMap(ExcelWorksheet sheet)
        {
            var map = new Dictionary<string, int>();
            if (sheet?.Dimension == null) return map;

            int cols = sheet.Dimension.End.Column;
            for (int c = 1; c <= cols; c++)
            {
                string header = ShrinkString(sheet.Cells[1, c].Text);
                if (!string.IsNullOrEmpty(header) && !map.ContainsKey(header))
                    map[header] = c;
            }
            return map;
        }

        public static int GetColumnNumber(Dictionary<string, int> headerMap, string columnName)
        {
            if (headerMap == null || string.IsNullOrWhiteSpace(columnName)) return -1;
            string key = ShrinkString(columnName);
            return headerMap.TryGetValue(key, out int col) ? col : -1;
        }

        /// <summary>
        /// True when the cell has an EXPLICIT (non-theme) solid fill that isn't white. Uses
        /// GetCellFillRgb so theme/banding fills (which have no direct RGB) are NOT mistaken for a
        /// highlight. This is the "any color" highlight test — any real fill color the user applied
        /// counts, regardless of which color it is.
        /// </summary>
        public static bool IsCellHighlighted(ExcelWorksheet sheet, int row, int col)
        {
            if (sheet == null || col <= 0 || row <= 0) return false;

            string rgb = GetCellFillRgb(sheet, row, col);
            if (string.IsNullOrEmpty(rgb)) return false;

            return !rgb.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase)
                && !rgb.Equals("FFFFFFFF", StringComparison.OrdinalIgnoreCase)
                && !rgb.Equals("00000000", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Returns the cell's solid-fill RGB as an 8-digit ARGB hex string (e.g. "FF00B050"),
        /// or empty string if the cell has no resolvable direct fill color. Theme-based fills
        /// (which have no direct Rgb) return empty, so they are NOT mistaken for a real highlight.
        /// </summary>
        public static string GetCellFillRgb(ExcelWorksheet sheet, int row, int col)
        {
            if (sheet == null || col <= 0 || row <= 0) return "";

            var fill = sheet.Cells[row, col].Style.Fill;
            if (fill == null || fill.PatternType == OfficeOpenXml.Style.ExcelFillStyle.None) return "";

            var bg = fill.BackgroundColor;
            if (bg == null) return "";

            // A theme-based fill (e.g. row banding / table styling) is NOT a manual highlight, even
            // though EPPlus may resolve it to a concrete RGB. Treat any theme fill as "no highlight"
            // so only colors a user explicitly applied to a cell count. The Theme property's exact
            // type varies across EPPlus versions, so probe it defensively.
            if (IsThemeFill(bg)) return "";

            string rgb = bg.Rgb;
            return string.IsNullOrEmpty(rgb) ? "" : rgb.ToUpperInvariant();
        }

        /// <summary>
        /// True when an ExcelColor is driven by a theme color rather than an explicit RGB.
        /// Uses reflection so it works regardless of whether EPPlus exposes Theme as int?, an enum?,
        /// or another nullable type across versions.
        /// </summary>
        private static bool IsThemeFill(OfficeOpenXml.Style.ExcelColor bg)
        {
            try
            {
                var prop = bg.GetType().GetProperty("Theme");
                if (prop == null) return false;
                object themeVal = prop.GetValue(bg);
                return themeVal != null;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// True when the cell's fill matches the given target color. Target may be a 6- or 8-digit
        /// hex (with or without leading '#'); comparison ignores a leading alpha byte. If target is
        /// blank, falls back to the generic IsCellHighlighted (any non-white fill).
        /// </summary>
        public static bool IsCellHighlightedColor(ExcelWorksheet sheet, int row, int col, string targetHex)
        {
            if (string.IsNullOrWhiteSpace(targetHex))
                return IsCellHighlighted(sheet, row, col);

            string actual = GetCellFillRgb(sheet, row, col);
            if (string.IsNullOrEmpty(actual)) return false;

            string t = targetHex.Trim().TrimStart('#').ToUpperInvariant();
            // Normalize both to last 6 hex digits (RGB without alpha) for a robust compare.
            string Last6(string s) => s.Length >= 6 ? s.Substring(s.Length - 6) : s;
            return Last6(actual) == Last6(t);
        }
    }
}
