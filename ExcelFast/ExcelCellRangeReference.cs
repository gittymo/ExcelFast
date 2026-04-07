namespace ExcelFast;

public sealed class ExcelCellRangeReference
{
    public ExcelCellRangeReference(ExcelCell startCell, ExcelCell endCell)
    {
        ArgumentNullException.ThrowIfNull(startCell);
        ArgumentNullException.ThrowIfNull(endCell);
        if (!string.Equals(startCell.CellReference.SheetName, endCell.CellReference.SheetName, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException("Start and end cells must be on the same sheet.");
        }

        StartReference = startCell.CellReference;
        EndReference = endCell.CellReference;
        RangeReference = $"{StartReference.ToString()}:{EndReference.ToString()}";

        // Next we want to create column-based lists of cells in the range for ease of access for functions like VLOOKUP. We iterate column by column, then row by row, to ensure that cells are created in the same order they would be if accessed via the indexer on ExcelWorksheet.
        for (int col = StartReference.ColumnIndex; col <= EndReference.ColumnIndex; col++)
        {
            List<ExcelCell?> cellsInColumn = new List<ExcelCell?>();
            for (int row = StartReference.RowIndex; row <= EndReference.RowIndex; row++)
            {
                ExcelCell cell = startCell.Worksheet.GetOrCreateCell(col, row);
                cellsInColumn.Add(cell);
            }
            _cellsInRange.Add(cellsInColumn);
        }
    }

    public static ExcelCellRangeReference GetExcelCellRangeReference(string rangeReference, ExcelWorksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(rangeReference);
        ArgumentNullException.ThrowIfNull(worksheet);
        string trimmedRangeReference = rangeReference.Trim();
        string[] parts = trimmedRangeReference.Split(':', 2);
        if (parts.Length != 2 || string.IsNullOrWhiteSpace(parts[0]) || string.IsNullOrWhiteSpace(parts[1]))
        {
            throw new ArgumentException($"Invalid range reference: '{rangeReference}'.", nameof(rangeReference));
        }

        ExcelCellReference StartReference = ExcelCellReference.GetExcelCellReference(parts[0].Trim(), worksheet);

        string endReferenceText = parts[1].Trim();
        if (StartReference.SheetName is not null && endReferenceText.IndexOf('!') < 0)
        {
            string sheetPrefix = StartReference.SheetName.IndexOfAny(new[] { ' ', '!', '\'' }) >= 0
                ? $"'{StartReference.SheetName}'"
                : StartReference.SheetName;
            endReferenceText = $"{sheetPrefix}!{endReferenceText}";
        }

        ExcelCellReference EndReference = ExcelCellReference.GetExcelCellReference(endReferenceText, worksheet);
        if (!string.IsNullOrWhiteSpace(EndReference.SheetName) && !string.Equals(StartReference.SheetName, EndReference.SheetName, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException($"Invalid range reference: '{rangeReference}'. Start and end references must use the same sheet.", nameof(rangeReference));
        }

        return new ExcelCellRangeReference(StartReference.Cell, EndReference.Cell);
    }

    bool IsInRange(ExcelCellReference cellReference)
    {
        return cellReference.RowIndex >= StartReference.RowIndex &&
               cellReference.RowIndex <= EndReference.RowIndex &&
               cellReference.ColumnIndex >= StartReference.ColumnIndex &&
               cellReference.ColumnIndex <= EndReference.ColumnIndex;
    }

    public bool IsInRange(ExcelCell cell)
    {
        return IsInRange(cell.CellReference);
    }

    public bool IsInRange(string cellReference, ExcelWorksheet worksheet)
    {
        return IsInRange(ExcelCellReference.GetExcelCellReference(cellReference, worksheet));
    }

    public void Set(dynamic value)
    {
        for (int columnIndex = 0; columnIndex < _cellsInRange.Count; columnIndex++)
        {
            List<ExcelCell?> columnCells = _cellsInRange[columnIndex];
            for (int rowIndex = 0; rowIndex < columnCells.Count; rowIndex++)
            {
                columnCells[rowIndex]?.Set(value);
            }
        }
    }

    public void RemoveCell(ExcelCell cellToRemove)
    {
        if (IsInRange(cellToRemove)) {
            foreach (List<ExcelCell?> columnCells in _cellsInRange)
            {
                for (int i = 0; i < columnCells.Count; i++)
                {
                    if (ReferenceEquals(columnCells[i], cellToRemove))
                    {
                        columnCells[i] = null;
                        return;
                    }
                }
            }
        }
    }

    public void UpdateCellValue(ExcelCell cellToUpdate)
    {
        if (IsInRange(cellToUpdate))
        {
            foreach (List<ExcelCell?> columnCells in _cellsInRange)
            {
                for (int i = 0; i < columnCells.Count; i++)
                {
                    if (ReferenceEquals(columnCells[i], cellToUpdate))
                    {
                        columnCells[i] = cellToUpdate;
                        return;
                    }
                }
            }
        }
    }

    public void AddCell(ExcelCell cellToAdd)
    {
        if (IsInRange(cellToAdd))
        {
            foreach (List<ExcelCell?> columnCells in _cellsInRange)
            {
                for (int i = 0; i < columnCells.Count; i++)
                {
                    if (columnCells[i] == null)
                    {
                        columnCells[i] = cellToAdd;
                        return;
                    }
                }
            }
        }
    }

    public string RangeReference { get; }
    public ExcelCellReference StartReference { get; }
    public ExcelCellReference EndReference { get; }
    public bool IsRange => RangeReference.Contains(':');
    private List<List<ExcelCell?>> _cellsInRange = new List<List<ExcelCell?>>();
}