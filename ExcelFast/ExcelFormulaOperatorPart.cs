namespace ExcelFast;

/// <summary>
/// An operator or punctuation token in a formula.
/// Single-character: <c>+</c> <c>-</c> <c>*</c> <c>/</c> <c>^</c> <c>&amp;</c>
/// <c>=</c> <c>&lt;</c> <c>&gt;</c> <c>,</c> <c>(</c> <c>)</c>.
/// Two-character: <c>&lt;&gt;</c> <c>&lt;=</c> <c>&gt;=</c>.
/// <see cref="Value"/> returns the operator text.
/// </summary>
public sealed class ExcelFormulaOperatorPart : ExcelFormulaPartBase
{
    public ExcelFormulaOperatorPart(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        Value = value;
    }

    public override string Value { get; }

    public override string Text => Value;
}
