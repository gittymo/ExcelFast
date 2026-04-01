namespace ExcelFast;

/// <summary>
/// A single-cell reference in a formula, e.g. <c>A1</c>, <c>$B$2</c>,
/// <c>Sheet1!C3</c>, or <c>'My Sheet'!A1</c>.
/// <see cref="Value"/> returns the reference exactly as it appears in the formula.
/// </summary>
public sealed class ExcelCellReferencePart : ExcelFormulaPartBase
{
    public ExcelCellReferencePart(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        CellReference = new ExcelCellReference(value);
    }

    public override string? Value { get; }

    public ExcelCellReference CellReference { get; }
}
