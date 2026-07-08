namespace PayrollOutputEngine.Models
{
    public enum RowFilterType
    {
        All,
        HighlightedOnly,
        UnhighlightedOnly
    }

    public enum SourceType
    {
        InputColumn,
        Static,
        Concat
    }

    public enum TransformType
    {
        None,
        Trim,
        Uppercase,
        Lowercase,
        CapitalizeWords,
        RegexReplace,
        RegexValidate,
        MapValues,
        Lookup,
        NormalizeBankName,
        IsPresent,
        DateFormat,
        AmountFormat
    }
}
