namespace ExcelFast;

/// <summary>
/// Base class for all formula parts produced by <see cref="ExcelFormula.ParseParts"/>.
/// Every part exposes its formula-level text through <see cref="Value"/>.
/// </summary>
public abstract class ExcelFormulaPartBase
{
    /// <summary>
    /// The string representation of this part as it would appear in an Excel formula.
    /// For string constants this is the unquoted content; for all other parts it is
    /// the raw formula text (e.g. "3.14", "A1", "SUM(A1:A10)", "+").
    /// </summary>
    public abstract dynamic? Value { get; }

    public abstract string? Text { get; }

    public override string ToString() => Value ?? string.Empty;
}
