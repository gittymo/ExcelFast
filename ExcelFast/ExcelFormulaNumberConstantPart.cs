namespace ExcelFast;

/// <summary>
/// A numeric literal in a formula, e.g. <c>3</c>, <c>3.14</c>, <c>1.5E+3</c>.
/// <see cref="Value"/> returns the raw numeric text as it appears in the formula.
/// </summary>
public sealed class ExcelFormulaNumberConstantPart : ExcelFormulaPartBase
{
    public ExcelFormulaNumberConstantPart(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        Value = value;
    }

    public override string Value { get; }

    public override string Text => Value;
}
