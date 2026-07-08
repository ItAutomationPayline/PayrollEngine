using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using OfficeOpenXml;
using PayrollOutputEngine.Models;
using PayrollOutputEngine.Services;

namespace PayrollOutputEngine.Engine
{
    public class OutputBuilder
    {
        private readonly LookupService _lookups;

        public OutputBuilder(LookupService lookups)
        {
            _lookups = lookups;
        }
        
        public class BuildResult
        {
            public bool Saved;
            public string FilePath;
            public int RowsWritten;
        }

        /// <summary>
        /// Writes a group of OutputDefinitions that all share the same TargetWorkbook into ONE
        /// workbook (one sheet per definition), then saves it. If a definition's TargetWorkbook is
        /// blank, the group will normally contain just that single definition (legacy 1-file-per-output).
        /// </summary>
        public BuildResult BuildWorkbook(
            List<(OutputDefinition def, List<ColumnMapping> columns)> group,
            ExcelPackage inputPackage,
            string inputFileName,
            string runFolder,
            string clientName,
            ref int fileCounter)
        {
            var result = new BuildResult();
            if (group == null || group.Count == 0) return result;

            using (var outputPackage = new ExcelPackage())
            {
                int totalRows = 0;
                bool anySheetCreated = false;

                foreach (var (def, columns) in group)
                {
                    int rows = BuildSheet(def, columns, inputPackage, outputPackage, inputFileName, out bool created);
                    totalRows += rows;
                    anySheetCreated |= created;
                }

                if (!anySheetCreated)
                {
                    Logger.Log($"[{group[0].def.OutputId}] Skipped workbook - no sheets created.");
                    return result;
                }

                // File name comes from the first definition in the group.
                var firstDef = group[0].def;
                string fileName = ResolveFileName(firstDef.OutputFileNamePattern, fileCounter, inputFileName, clientName);
                string fullPath = Path.Combine(runFolder, fileName);
                outputPackage.SaveAs(new FileInfo(fullPath));

                fileCounter++;
                result.Saved = true;
                result.FilePath = fullPath;
                result.RowsWritten = totalRows;

                Logger.Log($"Created '{fileName}' with {group.Count} sheet(s), {totalRows} total data row(s).");
            }

            return result;
        }

        /// <summary>
        /// Builds one worksheet (for one OutputDefinition) inside the given output package.
        /// Returns the number of data rows written. 'created' indicates whether a sheet was added
        /// (true even for header-only sheets when AlwaysCreate=TRUE).
        /// </summary>
        private int BuildSheet(
            OutputDefinition def,
            List<ColumnMapping> columns,
            ExcelPackage inputPackage,
            ExcelPackage outputPackage,
            string inputFileName,
            out bool created)
        {
            created = false;

            if (!def.Enabled)
            {
                Logger.Log($"[{def.OutputId}] Skipped - disabled in config.");
                return 0;
            }

            if (!MatchesClientFilter(def.ClientFilter, inputFileName))
            {
                Logger.Log($"[{def.OutputId}] Skipped - ClientFilter '{def.ClientFilter}' does not match input file name.");
                return 0;
            }

            var applicableColumns = columns
                .Where(c => MatchesClientFilter(c.ClientFilter, inputFileName))
                .OrderBy(c => c.OutputColumn)
                .ToList();

            if (applicableColumns.Count == 0)
            {
                Logger.Log($"[{def.OutputId}] Skipped - no applicable columns for this client.");
                return 0;
            }

            // Resolve the list of input sheets to iterate (primary + any additional, unioned).
            var inputSheetNames = new List<string> { def.PrimaryInputSheet };
            if (!string.IsNullOrWhiteSpace(def.AdditionalInputSheets))
            {
                inputSheetNames.AddRange(
                    def.AdditionalInputSheets.Split(',')
                        .Select(s => s.Trim())
                        .Where(s => s.Length > 0));
            }

            // Create the output sheet up front so AlwaysCreate can emit a header-only sheet.
            var outSheet = outputPackage.Workbook.Worksheets.Add(
                string.IsNullOrWhiteSpace(def.OutputSheetName) ? def.OutputId : def.OutputSheetName);
            created = true;

            // Header row: one cell per distinct OutputColumn. When multiple mappings target the same
            // OutputColumn (per-sheet overrides via AppliesToSheet), the header text is taken from the
            // default (blank AppliesToSheet) mapping if present, otherwise the first by config order.
            var headerByColumn = new Dictionary<int, ColumnMapping>();
            foreach (var col in applicableColumns)
            {
                bool isDefault = string.IsNullOrWhiteSpace(col.AppliesToSheet);
                if (!headerByColumn.TryGetValue(col.OutputColumn, out var existing)
                    || (isDefault && !string.IsNullOrWhiteSpace(existing.AppliesToSheet)))
                {
                    headerByColumn[col.OutputColumn] = col;
                }
            }

            foreach (var kv in headerByColumn)
            {
                outSheet.Cells[1, kv.Key].Value = kv.Value.OutputHeader;
                outSheet.Cells[1, kv.Key].Style.Font.Bold = true;
            }

            int outRow = 2;

            // HeaderOnly: emit just the header row, never read input rows.
            if (def.HeaderOnly)
            {
                if (outSheet.Dimension != null)
                    outSheet.Cells[outSheet.Dimension.Address].AutoFitColumns();
                Logger.Log($"[{def.OutputId}] Sheet '{outSheet.Name}' written (header-only by config).");
                return 0;
            }

            foreach (var sheetName in inputSheetNames)
            {
                // Support a "RealSheet#tag" syntax so the SAME physical sheet can be listed more
                // than once (e.g. one pass for Hardship Allowance, another for Travel Allowance).
                // The text before '#' is the actual worksheet to read; the full tagged label is what
                // AppliesToSheet matches against, letting each pass scope to different columns.
                string physicalSheet = StripPassTag(sheetName);

                var inSheet = SheetUtils.GetSheet(inputPackage, physicalSheet);
                if (inSheet?.Dimension == null)
                {
                    if (!string.Equals(SheetUtils.ShrinkString(physicalSheet), SheetUtils.ShrinkString(def.PrimaryInputSheet))
                        || inputSheetNames.Count > 1)
                        Logger.Log($"[{def.OutputId}] Note - input sheet '{physicalSheet}' not found or empty; skipped.");
                    continue;
                }

                var headerMap = SheetUtils.BuildHeaderMap(inSheet);
                int filterCol = SheetUtils.GetColumnNumber(headerMap, def.RowFilterColumn);
                int requireCol = string.IsNullOrWhiteSpace(def.RequireNonEmptyColumn)
                    ? -1 : SheetUtils.GetColumnNumber(headerMap, def.RequireNonEmptyColumn);
                int lastRow = inSheet.Dimension.End.Row;

                // Effective columns for THIS source sheet: for each OutputColumn, prefer a mapping
                // whose AppliesToSheet matches this sheet; otherwise fall back to the default
                // (blank AppliesToSheet) mapping. This is how one output column can read different
                // sources depending on which unioned sheet the current row came from.
                // Column scoping matches against the TAGGED label (e.g. "Master Payroll#travel"),
                // so two passes over the same physical sheet can select different columns.
                var effectiveColumns = ResolveEffectiveColumns(applicableColumns, sheetName);

                // Cross-sheet join indexes use the PHYSICAL sheet name (tags are irrelevant to joins).
                BuildSecondaryIndexes(inputPackage, physicalSheet, effectiveColumns,
                    out var secondarySheets, out var secondaryHeaderMaps, out var secondaryIndexes);

                for (int r = 2; r <= lastRow; r++)
                {
                    if (requireCol > 0 && string.IsNullOrWhiteSpace(inSheet.Cells[r, requireCol].Text)) continue;
                    if (!PassesRowFilter(def, inSheet, r, filterCol)) continue;
                    if (!RuleEvaluator.Passes(def.ExtraExclusionRule, inSheet, r, headerMap)) continue;

                    // Pre-pass: evaluate any row-level gates BEFORE writing cells, so a blocked row
                    // never leaves partial output behind.
                    bool rowAllowed = true;

                    // Highlight gate is an OR-group: if ANY column marked RequireSourceHighlightForRow
                    // has a highlighted source cell, the row qualifies. (With a single such column this
                    // is identical to the old behavior; with several it means "emit if any flagged
                    // field changed" — e.g. Designation OR Date of Joining highlighted.)
                    var highlightGateCols = effectiveColumns.Where(c => c.RequireSourceHighlightForRow).ToList();
                    if (highlightGateCols.Count > 0)
                    {
                        bool anyHighlighted = false;
                        foreach (var col in highlightGateCols)
                        {
                            ResolveCell(col, physicalSheet, inSheet, headerMap, r,
                                secondarySheets, secondaryHeaderMaps, secondaryIndexes,
                                out _, out bool srcHl);
                            if (srcHl) { anyHighlighted = true; break; }
                        }
                        if (!anyHighlighted) rowAllowed = false;
                    }

                    if (rowAllowed)
                    {
                        foreach (var col in effectiveColumns)
                        {
                            string gateMode = (col.RequireNonEmptyToEmitRow ?? "").Trim().ToUpperInvariant();
                            if (gateMode == "TRUE" || gateMode == "NONZERO")
                            {
                                ResolveCell(col, physicalSheet, inSheet, headerMap, r,
                                    secondarySheets, secondaryHeaderMaps, secondaryIndexes,
                                    out string gateVal, out _);

                                bool blank = string.IsNullOrWhiteSpace(gateVal);
                                bool zero = false;
                                if (gateMode == "NONZERO" && !blank)
                                {
                                    string numeric = System.Text.RegularExpressions.Regex.Replace(
                                        gateVal, "[^0-9.-]", "");
                                    if (double.TryParse(numeric, System.Globalization.NumberStyles.Any,
                                            System.Globalization.CultureInfo.InvariantCulture, out double amt))
                                        zero = (amt == 0);
                                }
                                if (blank || zero) { rowAllowed = false; break; }
                            }
                        }
                    }
                    if (!rowAllowed) continue;

                    bool wroteAnyCell = false;

                    foreach (var col in effectiveColumns)
                    {
                        bool ok = ResolveCell(
                            col, physicalSheet, inSheet, headerMap, r,
                            secondarySheets, secondaryHeaderMaps, secondaryIndexes,
                            out string value, out bool sourceHighlighted);

                        if (ok && !string.IsNullOrEmpty(value))
                        {
                            var outCell = outSheet.Cells[outRow, col.OutputColumn];

                            // AmountFormat columns are written as a TRUE numeric value (with a "0.00"
                            // display format) instead of text, so the cells can be summed/used in
                            // formulas in the output workbook. All other columns are written as-is.
                            if (col.Transform == TransformType.AmountFormat
                                && double.TryParse(value, System.Globalization.NumberStyles.Any,
                                       System.Globalization.CultureInfo.InvariantCulture, out double amountValue))
                            {
                                outCell.Value = amountValue;
                                outCell.Style.Numberformat.Format = AmountNumberFormat(col.TransformParam);
                            }
                            else
                            {
                                outCell.Value = value;
                            }

                            // Unconditional fill: every emitted row gets this color.
                            if (!string.IsNullOrWhiteSpace(col.HighlightColor))
                            {
                                outCell.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                                outCell.Style.Fill.BackgroundColor.SetColor(ResolveColor(col.HighlightColor));
                            }

                            // Conditional fill: only when the source input cell was itself colored.
                            if (!string.IsNullOrWhiteSpace(col.HighlightIfSourceColored) && sourceHighlighted)
                            {
                                outCell.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                                outCell.Style.Fill.BackgroundColor.SetColor(ResolveColor(col.HighlightIfSourceColored));
                            }

                            wroteAnyCell = true;
                        }
                    }

                    if (wroteAnyCell) outRow++;
                }
            }

            int rowsWritten = outRow - 2;

            if (rowsWritten == 0 && !def.AlwaysCreate)
            {
                // Remove the empty sheet to preserve legacy "skip if empty" behavior.
                outputPackage.Workbook.Worksheets.Delete(outSheet);
                created = false;
                Logger.Log($"[{def.OutputId}] Skipped - no rows matched the filter / no data to write.");
                return 0;
            }

            if (outSheet.Dimension != null)
                outSheet.Cells[outSheet.Dimension.Address].AutoFitColumns();

            Logger.Log($"[{def.OutputId}] Sheet '{outSheet.Name}' written with {rowsWritten} data row(s)" +
                       (rowsWritten == 0 ? " (header-only)." : "."));
            return rowsWritten;
        }

        // ---------------------------------------------------------------
        // Row / column resolution
        // ---------------------------------------------------------------

        private bool PassesRowFilter(OutputDefinition def, ExcelWorksheet sheet, int row, int filterCol)
        {
            if (def.RowFilter == RowFilterType.All) return true;
            if (filterCol <= 0) return true; // can't evaluate -> don't block

            bool highlighted = SheetUtils.IsCellHighlighted(sheet, row, filterCol);
            return def.RowFilter == RowFilterType.HighlightedOnly ? highlighted : !highlighted;
        }

        private bool ResolveCell(
            ColumnMapping col,
            string currentSheetName,
            ExcelWorksheet currentSheet,
            Dictionary<string, int> currentHeaderMap,
            int row,
            Dictionary<string, ExcelWorksheet> secondarySheets,
            Dictionary<string, Dictionary<string, int>> secondaryHeaderMaps,
            Dictionary<string, Dictionary<string, int>> secondaryIndexes,
            out string value,
            out bool sourceHighlighted)
        {
            value = "";
            string raw;
            bool cellHighlighted = true;

            switch (col.SourceType)
            {
                case SourceType.Static:
                    raw = col.StaticValue ?? "";
                    break;

                case SourceType.Concat:
                    raw = ResolveConcat(col, currentSheet, currentHeaderMap, row);
                    break;

                case SourceType.InputColumn:
                default:
                    raw = ResolveInputColumn(col, currentSheetName, currentSheet, currentHeaderMap, row,
                                              secondarySheets, secondaryHeaderMaps, secondaryIndexes,
                                              out cellHighlighted);
                    break;
            }

            sourceHighlighted = cellHighlighted;

            if (col.OnlyIfCellHighlighted && !cellHighlighted)
                return false;

            value = TransformService.Apply(col.Transform, raw, col.TransformParam, _lookups);
            return true;
        }

        private string ResolveInputColumn(
            ColumnMapping col,
            string currentSheetName,
            ExcelWorksheet currentSheet,
            Dictionary<string, int> currentHeaderMap,
            int row,
            Dictionary<string, ExcelWorksheet> secondarySheets,
            Dictionary<string, Dictionary<string, int>> secondaryHeaderMaps,
            Dictionary<string, Dictionary<string, int>> secondaryIndexes,
            out bool cellHighlighted)
        {
            cellHighlighted = true;
            string targetSheetName = string.IsNullOrWhiteSpace(col.InputSheet) ? currentSheetName : col.InputSheet;
            bool isCurrent = SheetUtils.ShrinkString(targetSheetName) == SheetUtils.ShrinkString(currentSheetName);

            if (isCurrent)
            {
                int c = SheetUtils.GetColumnNumber(currentHeaderMap, col.InputHeader);
                if (c <= 0) return "";
                cellHighlighted = SheetUtils.IsCellHighlightedColor(currentSheet, row, c,
                    ResolveSourceHighlightHex(col.SourceHighlightColor));
                return ReadCell(currentSheet, row, c, col.Transform);
            }

            // Cross-sheet join
            string key = SheetUtils.ShrinkString(targetSheetName);
            if (!secondarySheets.TryGetValue(key, out var secSheet)) return "";
            if (!secondaryIndexes.TryGetValue(key, out var index)) return "";

            int joinCol = SheetUtils.GetColumnNumber(currentHeaderMap, col.JoinKeyHeader);
            if (joinCol <= 0) return "";

            string joinValue = SheetUtils.ShrinkString(currentSheet.Cells[row, joinCol].Text);
            if (!index.TryGetValue(joinValue, out int secRow)) return "";

            int valCol = SheetUtils.GetColumnNumber(secondaryHeaderMaps[key], col.InputHeader);
            return valCol > 0 ? ReadCell(secSheet, secRow, valCol, col.Transform) : "";
        }

        /// <summary>
        /// Reads a cell as text. For DateFormat columns, prefers the cell's underlying value
        /// (DateTime or Excel serial number) and returns an unambiguous ISO yyyy-MM-dd string so
        /// the DateFormat transform never has to guess at a locale-formatted display string.
        /// String date cells (e.g. "03/09/1982") are passed through to the transform for parsing.
        /// </summary>
        private string ReadCell(ExcelWorksheet sheet, int row, int col, TransformType transform)
        {
            if (transform != TransformType.DateFormat)
                return sheet.Cells[row, col].Text;

            object v = sheet.Cells[row, col].Value;

            if (v is DateTime dt)
                return dt.ToString("yyyy-MM-dd");

            // EPPlus stores true dates as OLE Automation serial doubles.
            if (v is double d)
            {
                try { return DateTime.FromOADate(d).ToString("yyyy-MM-dd"); }
                catch { /* not a date serial; fall through */ }
            }

            // Strings (and anything else) go to the transform as raw text for parsing.
            return v?.ToString() ?? "";
        }

        private string ResolveConcat(ColumnMapping col, ExcelWorksheet sheet, Dictionary<string, int> headerMap, int row)
        {
            var headers = (col.InputHeader ?? "")
                .Split(',')
                .Select(h => h.Trim())
                .Where(h => h.Length > 0)
                .ToList();

            var values = headers
                .Select(h => SheetUtils.GetColumnNumber(headerMap, h))
                .Select(c => c > 0 ? sheet.Cells[row, c].Text : "")
                .ToList();

            if (!string.IsNullOrWhiteSpace(col.TransformParam))
            {
                try { return string.Format(col.TransformParam, values.ToArray()); }
                catch { /* fall through */ }
            }

            return string.Join(" ", values.Where(v => !string.IsNullOrWhiteSpace(v)));
        }

        // ---------------------------------------------------------------
        // Secondary-sheet join index building
        // ---------------------------------------------------------------

        /// <summary>
        /// For a given source sheet, returns one mapping per OutputColumn. When multiple mappings
        /// share an OutputColumn, the one whose AppliesToSheet matches the source sheet wins; if none
        /// match, the default (blank AppliesToSheet) mapping is used. Columns with no matching and no
        /// default mapping are omitted for this sheet (they resolve blank). Preserves OutputColumn order.
        /// </summary>
        /// <summary>
        /// Removes a "#tag" suffix from a sheet label, returning the real worksheet name.
        /// "Master Payroll - May 2026#travel" -> "Master Payroll - May 2026". No '#' -> unchanged.
        /// </summary>
        private static string StripPassTag(string sheetLabel)
        {
            if (string.IsNullOrEmpty(sheetLabel)) return sheetLabel;
            int hash = sheetLabel.IndexOf('#');
            return hash < 0 ? sheetLabel : sheetLabel.Substring(0, hash).Trim();
        }

        private List<ColumnMapping> ResolveEffectiveColumns(List<ColumnMapping> allColumns, string sheetName)
        {
            string sheetKey = SheetUtils.ShrinkString(sheetName);
            var byColumn = new Dictionary<int, ColumnMapping>();

            foreach (var col in allColumns)
            {
                bool matchesThisSheet = !string.IsNullOrWhiteSpace(col.AppliesToSheet)
                    && SheetUtils.ShrinkString(col.AppliesToSheet) == sheetKey;
                bool isDefault = string.IsNullOrWhiteSpace(col.AppliesToSheet);

                if (!byColumn.TryGetValue(col.OutputColumn, out var current))
                {
                    if (matchesThisSheet || isDefault) byColumn[col.OutputColumn] = col;
                    continue;
                }

                // A sheet-specific match always beats a previously stored default.
                bool currentIsDefault = string.IsNullOrWhiteSpace(current.AppliesToSheet);
                if (matchesThisSheet && currentIsDefault)
                    byColumn[col.OutputColumn] = col;
            }

            return byColumn.Values.OrderBy(c => c.OutputColumn).ToList();
        }

        private void BuildSecondaryIndexes(
            ExcelPackage inputPackage,
            string currentSheetName,
            List<ColumnMapping> columns,
            out Dictionary<string, ExcelWorksheet> secondarySheets,
            out Dictionary<string, Dictionary<string, int>> secondaryHeaderMaps,
            out Dictionary<string, Dictionary<string, int>> secondaryIndexes)
        {
            secondarySheets = new Dictionary<string, ExcelWorksheet>();
            secondaryHeaderMaps = new Dictionary<string, Dictionary<string, int>>();
            secondaryIndexes = new Dictionary<string, Dictionary<string, int>>();

            string currentKey = SheetUtils.ShrinkString(currentSheetName);

            foreach (var col in columns)
            {
                if (col.SourceType != SourceType.InputColumn) continue;
                if (string.IsNullOrWhiteSpace(col.InputSheet)) continue;

                string key = SheetUtils.ShrinkString(col.InputSheet);
                if (key == currentKey || secondarySheets.ContainsKey(key)) continue;

                var secSheet = SheetUtils.GetSheet(inputPackage, col.InputSheet);
                if (secSheet?.Dimension == null) continue;

                var secHeaderMap = SheetUtils.BuildHeaderMap(secSheet);
                string secKeyHeader = string.IsNullOrWhiteSpace(col.SecondaryJoinKeyHeader)
                    ? col.JoinKeyHeader : col.SecondaryJoinKeyHeader;
                int joinCol = SheetUtils.GetColumnNumber(secHeaderMap, secKeyHeader);
                var index = new Dictionary<string, int>();

                if (joinCol > 0)
                {
                    int secLastRow = secSheet.Dimension.End.Row;
                    for (int r = 2; r <= secLastRow; r++)
                    {
                        string k = SheetUtils.ShrinkString(secSheet.Cells[r, joinCol].Text);
                        if (!string.IsNullOrEmpty(k) && !index.ContainsKey(k))
                            index[k] = r;
                    }
                }

                secondarySheets[key] = secSheet;
                secondaryHeaderMaps[key] = secHeaderMap;
                secondaryIndexes[key] = index;
            }
        }

        // ---------------------------------------------------------------
        // Misc
        // ---------------------------------------------------------------

        private bool MatchesClientFilter(string clientFilter, string inputFileName)
        {
            return string.IsNullOrWhiteSpace(clientFilter)
                || Path.GetFileName(inputFileName).ToLower().Contains(clientFilter.ToLower());
        }

        /// <summary>
        /// Maps a friendly color name or hex string to a System.Drawing.Color for EPPlus fills.
        /// Accepts: yellow, green, lightgreen, orange, blue, lightblue, red, grey/gray, or
        /// a 6-digit ("RRGGBB") or 8-digit ("AARRGGBB") hex code.
        /// </summary>
        /// <summary>
        /// Resolves a source-highlight color spec (name or hex) to an 8-digit ARGB hex string for
        /// comparison against a cell's fill. Blank stays blank (meaning "any non-white fill").
        /// </summary>
        private string ResolveSourceHighlightHex(string spec)
        {
            if (string.IsNullOrWhiteSpace(spec)) return "";
            var c = ResolveColor(spec);
            return $"FF{c.R:X2}{c.G:X2}{c.B:X2}";
        }

        /// <summary>
        /// Builds an Excel number-format mask for an AmountFormat column based on its decimal-places
        /// param (same param the transform uses). Defaults to 2 decimals ("0.00"). Examples:
        /// param "0" -> "0", param "3" -> "0.000".
        /// </summary>
        private string AmountNumberFormat(string transformParam)
        {
            int decimals = 2;
            if (!string.IsNullOrWhiteSpace(transformParam)
                && int.TryParse(transformParam.Trim(), out int dp) && dp >= 0 && dp <= 10)
                decimals = dp;

            return decimals == 0 ? "0" : "0." + new string('0', decimals);
        }

        private System.Drawing.Color ResolveColor(string spec)
        {
            spec = (spec ?? "").Trim();

            switch (spec.ToLowerInvariant())
            {
                case "yellow": return System.Drawing.Color.FromArgb(255, 255, 0);
                case "green": return System.Drawing.Color.FromArgb(0, 176, 80);
                case "lightgreen": return System.Drawing.Color.FromArgb(198, 239, 206);
                case "orange": return System.Drawing.Color.FromArgb(255, 192, 0);
                case "blue": return System.Drawing.Color.FromArgb(142, 169, 219);
                case "lightblue": return System.Drawing.Color.FromArgb(189, 215, 238);
                case "red": return System.Drawing.Color.FromArgb(255, 0, 0);
                case "amber": return System.Drawing.Color.FromArgb(237, 186, 57);
                case "grey": return System.Drawing.Color.FromArgb(191, 191, 191);
                case "gray": return System.Drawing.Color.FromArgb(191, 191, 191);
            }

            string hex = spec.StartsWith("#") ? spec.Substring(1) : spec;
            try
            {
                if (hex.Length == 6)
                {
                    int rgb = Convert.ToInt32(hex, 16);
                    return System.Drawing.Color.FromArgb(
                        (rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
                }
                if (hex.Length == 8)
                {
                    long argb = Convert.ToInt64(hex, 16);
                    return System.Drawing.Color.FromArgb(
                        (int)((argb >> 24) & 0xFF), (int)((argb >> 16) & 0xFF),
                        (int)((argb >> 8) & 0xFF), (int)(argb & 0xFF));
                }
            }
            catch { /* fall through to default */ }

            // Default highlight: yellow.
            return System.Drawing.Color.FromArgb(255, 255, 0);
        }

        private string ResolveFileName(string pattern, int counter, string inputFileName, string clientName)
        {
            if (string.IsNullOrWhiteSpace(pattern))
                pattern = "{counter}]Output_{sourcefilename}";

            string baseName = Path.GetFileName(inputFileName);

            return pattern
                .Replace("{counter}", counter.ToString())
                .Replace("{sourcefilename}", baseName)
                .Replace("{client}", clientName ?? "")
                .Replace("{date}", DateTime.Now.ToString("yyyyMMdd"));
        }
    }
}
