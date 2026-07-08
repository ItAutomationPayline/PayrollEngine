namespace PayrollOutputEngine.Services
{
    /// <summary>
    /// Normalization rules used to make lookup keys comparable on both sides
    /// (the reference-file key column AND the runtime input value).
    /// "BankName" reproduces the ltd/limited/pvt/branch/'.' stripping + 'bank' suffix
    /// logic that was duplicated three times across the original codebase.
    /// </summary>
    public static class Normalizer
    {
        public static string Shrink(string value) => SheetUtils.ShrinkString(value);

        public static string BankName(string value)
        {
            string name = Shrink(value);
            name = name.Replace("ltd", "")
                       .Replace("limited", "")
                       .Replace("pvt", "")
                       .Replace("branch", "")
                       .Replace(".", "");

            if (!name.Contains("bank"))
                name += "bank";

            return name;
        }

        public static string Apply(string value, string mode)
        {
            switch ((mode ?? "shrink").Trim().ToLowerInvariant())
            {
                case "none":
                    return (value ?? "").Trim();
                case "bankname":
                    return BankName(value);
                case "shrink":
                default:
                    return Shrink(value);
            }
        }
    }
}
