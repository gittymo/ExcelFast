namespace ExcelFast;

/// <summary>
/// A string literal in a formula, e.g. the <c>"Hello"</c> in <c>IF(A1=1,"Hello","No")</c>.
/// <see cref="Value"/> returns the unquoted string content (Excel-style <c>""</c> escape
/// sequences are already resolved). Use <see cref="QuotedValue"/> to get the
/// double-quoted form suitable for re-serialising into a formula string.
/// </summary>
public sealed class ExcelFormulaStringConstantPart : ExcelFormulaPartBase
{
    public ExcelFormulaStringConstantPart(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        Value = value;
    }

    /// <inheritdoc/>
    /// <remarks>Returns the unquoted string content.</remarks>
    public override string Value { get; }

    public override string Text => Value;

    /// <summary>
    /// The value wrapped in double-quotes with internal double-quotes escaped
    /// using the Excel convention (<c>""</c>), ready for use in a formula string.
    /// </summary>
    public string QuotedValue => "\"" + Value.Replace("\"", "\"\"") + "\"";
}
