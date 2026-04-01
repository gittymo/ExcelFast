namespace ExcelFast;

public sealed class ExcelCellRangeReference
{
    public ExcelCellRangeReference(string rangeReference)
    {
        ArgumentNullException.ThrowIfNull(rangeReference);
        string trimmedRangeReference = rangeReference.Trim();
        string[] parts = trimmedRangeReference.Split(':', 2);
        if (parts.Length != 2 || string.IsNullOrWhiteSpace(parts[0]) || string.IsNullOrWhiteSpace(parts[1]))
        {
            throw new ArgumentException($"Invalid range reference: '{rangeReference}'.", nameof(rangeReference));
        }

        StartReference = new ExcelCellReference(parts[0]);

        string endReferenceText = parts[1].Trim();
        if (StartReference.SheetName is not null && endReferenceText.IndexOf('!') < 0)
        {
            string sheetPrefix = StartReference.SheetName.IndexOfAny(new[] { ' ', '!', '\'' }) >= 0
                ? $"'{StartReference.SheetName}'"
                : StartReference.SheetName;
            endReferenceText = $"{sheetPrefix}!{endReferenceText}";
        }

        EndReference = new ExcelCellReference(endReferenceText);
        if (!string.Equals(StartReference.SheetName, EndReference.SheetName, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException($"Invalid range reference: '{rangeReference}'. Start and end references must use the same sheet.", nameof(rangeReference));
        }

        RangeReference = trimmedRangeReference;
    }

    bool IsInRange(ExcelCellReference cellReference)
    {
        return cellReference.RowIndex >= StartReference.RowIndex &&
               cellReference.RowIndex <= EndReference.RowIndex &&
               cellReference.ColumnIndex >= StartReference.ColumnIndex &&
               cellReference.ColumnIndex <= EndReference.ColumnIndex;
    }

    bool IsInRange(ExcelCell cell)
    {
        return IsInRange(cell.CellReference);
    }

    bool IsInRange(string cellReference)
    {
        return IsInRange(new ExcelCellReference(cellReference));
    }

    public string RangeReference { get; }
    public ExcelCellReference StartReference { get; }
    public ExcelCellReference EndReference { get; }
    public bool IsRange => RangeReference.Contains(':');
}