using System.Collections.Generic;
using System.Linq;

namespace PayrollOutputEngine.Models
{
    /// <summary>
    /// One row of the "Outputs" sheet in Mapping_Config.xlsx — describes one
    /// generated report (equivalent to one class in the old ExcelAutomationService project).
    /// </summary>
    public class OutputDefinition
    {
        public string OutputId { get; set; }
        public string OutputLabel { get; set; }
        public string OutputSheetName { get; set; }

        /// <summary>
        /// Tokens supported: {counter} {sourcefilename} {client} {date}
        /// e.g. "{counter}]New Joinee_Master{sourcefilename}"
        /// </summary>
        public string OutputFileNamePattern { get; set; }

        public string PrimaryInputSheet { get; set; }

        /// <summary>
        /// Optional. When set, multiple OutputDefinitions that share the same TargetWorkbook
        /// are written as separate sheets into ONE workbook (instead of one workbook each).
        /// The file name comes from the FIRST definition (by config order) for that workbook.
        /// Blank = legacy behavior (one workbook per definition).
        /// </summary>
        public string TargetWorkbook { get; set; }

        /// <summary>
        /// When TRUE, the output sheet is always written even if zero data rows match
        /// (header-only sheet). Default FALSE preserves the legacy "skip if empty" behavior.
        /// </summary>
        public bool AlwaysCreate { get; set; } = false;

        /// <summary>
        /// When TRUE, only the header row is written — no input rows are read at all.
        /// Use for output sheets that must exist in the schema but have no source data yet
        /// (e.g. Absences, Addresses, Related People for a client that doesn't supply them).
        /// Implies AlwaysCreate.
        /// </summary>
        public bool HeaderOnly { get; set; } = false;

        /// <summary>
        /// Optional. Comma-separated list of ADDITIONAL input sheets whose rows are appended
        /// (unioned) below the PrimaryInputSheet's rows, e.g. "One Time Payment".
        /// Each extra sheet is processed with the same column mappings; a column simply
        /// resolves to blank if its InputHeader doesn't exist on that sheet.
        /// Blank = single-sheet behavior.
        /// </summary>
        public string AdditionalInputSheets { get; set; }

        public RowFilterType RowFilter { get; set; } = RowFilterType.All;
        public string RowFilterColumn { get; set; } = "HR ID";

        /// <summary>
        /// Optional. Input-sheet header that must be non-empty for a row to be emitted.
        /// Filters out trailing total/blank rows (e.g. a grand-total row with no Emp Code).
        /// Blank = no key requirement (legacy behavior).
        /// </summary>
        public string RequireNonEmptyColumn { get; set; }

        /// <summary>
        /// Simple "Header op Value" clauses separated by ';' and ANDed together.
        /// Supported ops: ==, !=, contains, notcontains
        /// e.g. "Event Type notcontains rehire"
        /// </summary>
        public string ExtraExclusionRule { get; set; }

        /// <summary>Only generate this output if the input file name contains this text. Blank = all clients.</summary>
        public string ClientFilter { get; set; }

        public bool Enabled { get; set; } = true;
    }

    /// <summary>
    /// One row of the "Columns" sheet — describes exactly one output column for one OutputDefinition.
    /// </summary>
    public class ColumnMapping
    {
        public string OutputId { get; set; }
        public int OutputColumn { get; set; }
        public string OutputHeader { get; set; }

        public SourceType SourceType { get; set; } = SourceType.InputColumn;

        /// <summary>Blank = use the OutputDefinition's PrimaryInputSheet.</summary>
        public string InputSheet { get; set; }

        /// <summary>
        /// For SourceType=InputColumn: the header to search for.
        /// For SourceType=Concat: a comma-separated list of headers, e.g. "firstname,surname".
        /// Ignored for SourceType=Static.
        /// </summary>
        public string InputHeader { get; set; }

        /// <summary>Header used to join InputSheet back to PrimaryInputSheet when they differ (usually "HR ID").</summary>
        public string JoinKeyHeader { get; set; } = "HR ID";

        /// <summary>
        /// Header of the join key column ON THE SECONDARY (InputSheet) side, when it differs from
        /// JoinKeyHeader on the primary sheet. Blank = use JoinKeyHeader for both sides.
        /// e.g. primary 'Emp Code' joins to secondary 'Employee ID'.
        /// </summary>
        public string SecondaryJoinKeyHeader { get; set; }

        public string StaticValue { get; set; }

        public TransformType Transform { get; set; } = TransformType.None;

        /// <summary>
        /// Meaning depends on Transform:
        ///   RegexReplace : "pattern=>replacement"
        ///   RegexValidate: "pattern=>fallbackIfInvalid"
        ///   MapValues    : "key1:val1;key2:val2;DEFAULT:val0"
        ///   Lookup       : the LookupName from the "Lookups" sheet
        /// For SourceType=Concat (Transform should normally be None): a composite format string, e.g. "{0} {1}"
        /// </summary>
        public string TransformParam { get; set; }

        /// <summary>
        /// Only write this field if the corresponding input cell itself is highlighted
        /// (used for "existing employee change request" style reports). Only evaluated
        /// when the value comes directly from PrimaryInputSheet.
        /// </summary>
        public bool OnlyIfCellHighlighted { get; set; }

        /// <summary>
        /// When TRUE, the ENTIRE output row is emitted only if this column's source input cell is
        /// colored/highlighted. Unlike OnlyIfCellHighlighted (which only blanks this one cell), this
        /// drops the whole row. Use to include only "changed" rows from a sheet — e.g. only employees
        /// whose Designation cell is colored should appear as Designation-Change rows. Scoped per
        /// source sheet via AppliesToSheet, so it won't affect rows from other unioned sheets.
        /// </summary>
        public bool RequireSourceHighlightForRow { get; set; }

        /// <summary>
        /// Optional. When checking whether this column's SOURCE cell is highlighted (for
        /// RequireSourceHighlightForRow and HighlightIfSourceColored), require this SPECIFIC fill
        /// color (hex like "FF00B050" or a known name like "green"). Blank = any non-white fill counts.
        /// Needed because theme/banding fills can otherwise be misread as highlights; naming the exact
        /// change color (e.g. the green used for designation changes) avoids false matches.
        /// </summary>
        public string SourceHighlightColor { get; set; }

        /// <summary>
        /// Row-emit gate based on THIS column's resolved value. Values:
        ///   "" / "FALSE"  -> no gate
        ///   "TRUE"        -> emit row only if value is non-blank
        ///   "NONZERO"     -> emit row only if value is non-blank AND not numerically zero
        /// Use NONZERO for amount passes (e.g. Hardship Allowance) so employees with a 0 amount
        /// don't produce a Variable-Pay entry. Scoped per source sheet/pass via AppliesToSheet.
        /// </summary>
        public string RequireNonEmptyToEmitRow { get; set; }

        /// <summary>Only include this column if the input file name contains this text. Blank = always include.</summary>
        public string ClientFilter { get; set; }

        /// <summary>
        /// Optional. When set, the output CELL for this column is filled with this background color
        /// on every emitted data row. Accepts a friendly name (yellow, green, orange, blue, red, grey)
        /// or a 6/8-digit hex code (e.g. "FFFF00" or "FFFFFF00"). Blank = no fill (default).
        /// Use to highlight key cells such as new-joiner HR IDs.
        /// </summary>
        public string HighlightColor { get; set; }

        /// <summary>
        /// Optional. When set, the output cell is filled with this color ONLY for rows where the
        /// SOURCE input cell (the one this column reads from) was itself colored/highlighted.
        /// Rows whose source cell is uncolored are left unfilled. Use for "change" rows where only
        /// the changed field should be highlighted — e.g. an existing employee's Designation cell is
        /// colored in Master Payroll, so the output Job Title cell gets colored, but unrelated rows
        /// (and other cells like HR ID) stay plain. Accepts the same color names/hex as HighlightColor.
        /// Independent of HighlightColor (which fills unconditionally on every emitted row).
        /// </summary>
        public string HighlightIfSourceColored { get; set; }

        /// <summary>
        /// Optional. Scopes this column mapping to rows that originate from a specific input sheet
        /// (matched against the sheet currently being iterated in a union via AdditionalInputSheets).
        /// When several mappings target the SAME OutputColumn, the engine picks the one whose
        /// AppliesToSheet matches the current source sheet; if none match, it uses the mapping with a
        /// blank AppliesToSheet as the default. Blank = applies to every source sheet (legacy behavior).
        /// This is what lets one output column read different sources per sheet — e.g. "Pay Element
        /// Short Code" = the 'Payment Header' column for allowance rows but the static text 'Annual CTC'
        /// for CTC rows from New Joiner Details.
        /// </summary>
        public string AppliesToSheet { get; set; }

        public string Notes { get; set; }
    }

    /// <summary>One row of the "Lookups" sheet — a named lookup table that Transform=Lookup can reference.</summary>
    public class LookupDefinition
    {
        public string LookupName { get; set; }
        public string ReferenceFileRole { get; set; }
        public string ReferenceSheet { get; set; }
        public string KeyColumnHeader { get; set; }
        public string ValueColumnHeader { get; set; }

        /// <summary>"Shrink" (default) | "BankName" | "None" — applied identically to table keys and runtime values.</summary>
        public string KeyNormalization { get; set; } = "Shrink";
    }

    /// <summary>One row of the "ReferenceFiles" sheet — resolves a logical role name to a file found in the Input folder.</summary>
    public class ReferenceFileDefinition
    {
        public string ReferenceFileRole { get; set; }
        public string FileNamePattern { get; set; }
    }

    public class MappingConfigModel
    {
        public List<OutputDefinition> Outputs { get; set; } = new List<OutputDefinition>();
        public List<ColumnMapping> Columns { get; set; } = new List<ColumnMapping>();
        public List<LookupDefinition> Lookups { get; set; } = new List<LookupDefinition>();
        public List<ReferenceFileDefinition> ReferenceFiles { get; set; } = new List<ReferenceFileDefinition>();

        public List<ColumnMapping> ColumnsFor(string outputId)
        {
            return Columns
                .Where(c => string.Equals(c.OutputId, outputId, System.StringComparison.OrdinalIgnoreCase))
                .ToList();
        }
    }
}
