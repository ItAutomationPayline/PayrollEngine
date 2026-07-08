using System.Collections.Generic;
using System.IO;
using OfficeOpenXml;
using PayrollOutputEngine.Models;

namespace PayrollOutputEngine.Services
{
    public static class ConfigLoader
    {
        public static MappingConfigModel Load(string configFilePath)
        {
            var model = new MappingConfigModel();

            using (var package = new ExcelPackage(new FileInfo(configFilePath)))
            {
                LoadOutputs(package, model);
                LoadColumns(package, model);
                LoadLookups(package, model);
                LoadReferenceFiles(package, model);
            }

            return model;
        }

        private static void LoadOutputs(ExcelPackage package, MappingConfigModel model)
        {
            var sheet = SheetUtils.GetSheet(package, "Outputs");
            if (sheet?.Dimension == null) return;

            var h = SheetUtils.BuildHeaderMap(sheet);
            int lastRow = sheet.Dimension.End.Row;

            for (int r = 2; r <= lastRow; r++)
            {
                string outputId = Text(sheet, r, h, "outputid");
                if (string.IsNullOrWhiteSpace(outputId)) continue;

                var def = new OutputDefinition
                {
                    OutputId = outputId,
                    OutputLabel = Text(sheet, r, h, "outputlabel"),
                    OutputSheetName = Text(sheet, r, h, "outputsheetname"),
                    OutputFileNamePattern = Text(sheet, r, h, "outputfilenamepattern"),
                    PrimaryInputSheet = Text(sheet, r, h, "primaryinputsheet"),
                    TargetWorkbook = Text(sheet, r, h, "targetworkbook"),
                    AlwaysCreate = ParseBool(Text(sheet, r, h, "alwayscreate"), false),
                    HeaderOnly = ParseBool(Text(sheet, r, h, "headeronly"), false),
                    AdditionalInputSheets = Text(sheet, r, h, "additionalinputsheets"),
                    RowFilterColumn = DefaultIfBlank(Text(sheet, r, h, "rowfiltercolumn"), "HR ID"),
                    RequireNonEmptyColumn = Text(sheet, r, h, "requirenonemptycolumn"),
                    ExtraExclusionRule = Text(sheet, r, h, "extraexclusionrule"),
                    ClientFilter = Text(sheet, r, h, "clientfilter"),
                    Enabled = ParseBool(Text(sheet, r, h, "enabled"), true)
                };

                string rf = SheetUtils.ShrinkString(Text(sheet, r, h, "rowfilter"));
                def.RowFilter = rf == "highlightedonly" ? RowFilterType.HighlightedOnly
                              : rf == "unhighlightedonly" ? RowFilterType.UnhighlightedOnly
                              : RowFilterType.All;

                model.Outputs.Add(def);
            }
        }

        private static void LoadColumns(ExcelPackage package, MappingConfigModel model)
        {
            var sheet = SheetUtils.GetSheet(package, "Columns");
            if (sheet?.Dimension == null) return;

            var h = SheetUtils.BuildHeaderMap(sheet);
            int lastRow = sheet.Dimension.End.Row;

            for (int r = 2; r <= lastRow; r++)
            {
                string outputId = Text(sheet, r, h, "outputid");
                if (string.IsNullOrWhiteSpace(outputId)) continue;

                var col = new ColumnMapping
                {
                    OutputId = outputId,
                    OutputColumn = ParseInt(Text(sheet, r, h, "outputcolumn"), 0),
                    OutputHeader = Text(sheet, r, h, "outputheader"),
                    InputSheet = Text(sheet, r, h, "inputsheet"),
                    InputHeader = Text(sheet, r, h, "inputheader"),
                    JoinKeyHeader = DefaultIfBlank(Text(sheet, r, h, "joinkeyheader"), "HR ID"),
                    SecondaryJoinKeyHeader = Text(sheet, r, h, "secondaryjoinkeyheader"),
                    StaticValue = Text(sheet, r, h, "staticvalue"),
                    TransformParam = Text(sheet, r, h, "transformparam"),
                    OnlyIfCellHighlighted = ParseBool(Text(sheet, r, h, "onlyifcellhighlighted"), false),
                    RequireSourceHighlightForRow = ParseBool(Text(sheet, r, h, "requiresourcehighlightforrow"), false),
                    SourceHighlightColor = Text(sheet, r, h, "sourcehighlightcolor"),
                    RequireNonEmptyToEmitRow = Text(sheet, r, h, "requirenonemptytoemitrow"),
                    ClientFilter = Text(sheet, r, h, "clientfilter"),
                    HighlightColor = Text(sheet, r, h, "highlightcolor"),
                    HighlightIfSourceColored = Text(sheet, r, h, "highlightifsourcecolored"),
                    AppliesToSheet = Text(sheet, r, h, "appliestosheet"),                    Notes = Text(sheet, r, h, "notes")
                };

                string src = SheetUtils.ShrinkString(Text(sheet, r, h, "sourcetype"));
                col.SourceType = src == "static" ? SourceType.Static
                               : src == "concat" ? SourceType.Concat
                               : SourceType.InputColumn;

                col.Transform = ParseTransform(SheetUtils.ShrinkString(Text(sheet, r, h, "transform")));

                model.Columns.Add(col);
            }
        }

        private static void LoadLookups(ExcelPackage package, MappingConfigModel model)
        {
            var sheet = SheetUtils.GetSheet(package, "Lookups");
            if (sheet?.Dimension == null) return;

            var h = SheetUtils.BuildHeaderMap(sheet);
            int lastRow = sheet.Dimension.End.Row;

            for (int r = 2; r <= lastRow; r++)
            {
                string name = Text(sheet, r, h, "lookupname");
                if (string.IsNullOrWhiteSpace(name)) continue;

                model.Lookups.Add(new LookupDefinition
                {
                    LookupName = name,
                    ReferenceFileRole = Text(sheet, r, h, "referencefilerole"),
                    ReferenceSheet = Text(sheet, r, h, "referencesheet"),
                    KeyColumnHeader = Text(sheet, r, h, "keycolumnheader"),
                    ValueColumnHeader = Text(sheet, r, h, "valuecolumnheader"),
                    KeyNormalization = DefaultIfBlank(Text(sheet, r, h, "keynormalization"), "Shrink")
                });
            }
        }

        private static void LoadReferenceFiles(ExcelPackage package, MappingConfigModel model)
        {
            var sheet = SheetUtils.GetSheet(package, "ReferenceFiles");
            if (sheet?.Dimension == null) return;

            var h = SheetUtils.BuildHeaderMap(sheet);
            int lastRow = sheet.Dimension.End.Row;

            for (int r = 2; r <= lastRow; r++)
            {
                string role = Text(sheet, r, h, "referencefilerole");
                if (string.IsNullOrWhiteSpace(role)) continue;

                model.ReferenceFiles.Add(new ReferenceFileDefinition
                {
                    ReferenceFileRole = role,
                    FileNamePattern = Text(sheet, r, h, "filenamepattern")
                });
            }
        }

        private static TransformType ParseTransform(string shrunk)
        {
            switch (shrunk)
            {
                case "trim": return TransformType.Trim;
                case "uppercase": return TransformType.Uppercase;
                case "lowercase": return TransformType.Lowercase;
                case "capitalizewords": return TransformType.CapitalizeWords;
                case "regexreplace": return TransformType.RegexReplace;
                case "regexvalidate": return TransformType.RegexValidate;
                case "mapvalues": return TransformType.MapValues;
                case "lookup": return TransformType.Lookup;
                case "normalizebankname": return TransformType.NormalizeBankName;
                case "ispresent": return TransformType.IsPresent;
                case "dateformat": return TransformType.DateFormat;
                case "amountformat": return TransformType.AmountFormat;
                default: return TransformType.None;
            }
        }

        private static string Text(ExcelWorksheet sheet, int row, Dictionary<string, int> headerMap, string header)
        {
            return headerMap.TryGetValue(header, out int c) ? (sheet.Cells[row, c].Text ?? "").Trim() : "";
        }

        private static string DefaultIfBlank(string value, string fallback) =>
            string.IsNullOrWhiteSpace(value) ? fallback : value;

        private static bool ParseBool(string text, bool fallback)
        {
            if (string.IsNullOrWhiteSpace(text)) return fallback;
            text = text.Trim().ToLowerInvariant();
            if (text == "true" || text == "yes" || text == "1") return true;
            if (text == "false" || text == "no" || text == "0") return false;
            return fallback;
        }

        private static int ParseInt(string text, int fallback) =>
            int.TryParse(text, out int v) ? v : fallback;
    }
}
