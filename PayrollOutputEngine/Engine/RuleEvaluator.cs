using System;
using System.Collections.Generic;
using OfficeOpenXml;
using PayrollOutputEngine.Services;

namespace PayrollOutputEngine.Engine
{
    /// <summary>
    /// Evaluates the OutputDefinition.ExtraExclusionRule text against one input row.
    /// Supports one or more "Header op Value" clauses separated by ';' and ANDed together.
    /// Supported ops: ==, !=, contains, notcontains  (case/whitespace-insensitive on both sides).
    /// Example: "Event Type notcontains rehire"
    /// </summary>
    public static class RuleEvaluator
    {
        private static readonly string[] Ops = { "notcontains", "contains", "!=", "==" };

        public static bool Passes(string ruleText, ExcelWorksheet sheet, int row, Dictionary<string, int> headerMap)
        {
            if (string.IsNullOrWhiteSpace(ruleText)) return true;

            foreach (var clause in ruleText.Split(';'))
            {
                if (string.IsNullOrWhiteSpace(clause)) continue;
                if (!EvaluateClause(clause.Trim(), sheet, row, headerMap))
                    return false;
            }
            return true;
        }

        private static bool EvaluateClause(string clause, ExcelWorksheet sheet, int row, Dictionary<string, int> headerMap)
        {
            foreach (var op in Ops)
            {
                int idx = clause.IndexOf(op, StringComparison.OrdinalIgnoreCase);
                if (idx <= 0) continue;

                string header = clause.Substring(0, idx).Trim();
                string expected = clause.Substring(idx + op.Length).Trim();

                int col = SheetUtils.GetColumnNumber(headerMap, header);
                string actual = col > 0 ? sheet.Cells[row, col].Text : "";

                string a = SheetUtils.ShrinkString(actual);
                string e = SheetUtils.ShrinkString(expected);

                switch (op)
                {
                    case "==": return a == e;
                    case "!=": return a != e;
                    case "contains": return a.Contains(e);
                    case "notcontains": return !a.Contains(e);
                }
            }

            // Unrecognized clause -> don't block the row
            return true;
        }
    }
}
