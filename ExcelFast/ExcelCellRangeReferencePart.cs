namespace ExcelFast;

/// <summary>
/// A cell-range reference in a formula, e.g. <c>A1:B10</c>,
/// <c>Sheet1!C3:D8</c>, or <c>'My Sheet'!A1:B2</c>.
/// <see cref="Value"/> returns the range exactly as it appears in the formula.
/// </summary>
public sealed class ExcelCellRangeReferencePart : ExcelFormulaPartBase
{
    public ExcelCellRangeReferencePart(string value, ExcelWorksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(value);
        ArgumentNullException.ThrowIfNull(worksheet);
        Value = ExcelCellRangeReference.GetExcelCellRangeReference(value, worksheet);
    }

    public override ExcelCellRangeReference? Value { get; }

    public override string? Text => Value?.ToString();
}