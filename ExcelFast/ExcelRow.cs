namespace ExcelFast;

using DocumentFormat.OpenXml.Spreadsheet;

public sealed class ExcelRow : IExcelCellListener
{
    public ExcelRow(ExcelWorksheet worksheet, Row row)
    {
        _worksheet = worksheet ?? throw new ArgumentNullException(nameof(worksheet));
        _row = row ?? throw new ArgumentNullException(nameof(row));
        uint cellRowIndex = row.RowIndex ?? throw new InvalidOperationException("The row does not have a row index.");
        _rowIndex = (int)cellRowIndex;
        foreach (Cell cell in row.OfType<Cell>())
        {
            ExcelCell excelCell = new ExcelCell(this, cell);
            /* _cells.Add(excelCell);
            string normalizedReference = $"{excelCell.CellReference.ColumnName}{excelCell.CellReference.RowIndex}";
            _worksheet._cellCache[normalizedReference] = excelCell; */
        }
    }

    public void Delete() {
        _cells.ToList().ForEach(c => c.Delete());
        _worksheet._rows.Delete(RowIndex);
    }

    internal void Save()
    {
        // Call the Save method on each ExcelCell object to save any changes back to the underlying OpenXML Cell objects.
        foreach (ExcelCell cell in _cells) {
            cell.Save();
        }

        // Remove all existing Cell elements from the underlying OpenXML Row object.
        _row.RemoveAllChildren<Cell>();

        // Now add new Cell elements to the row in order based on the cell references of the ExcelCell objects in the Cells
        // collection.
        foreach (ExcelCell cell in _cells.OrderBy(c => c.CellReference.ColumnIndex))
        {
            if (cell._value == null) continue; // If the cell value is null, we can skip adding it to the row since an empty cell in Excel is represented by the absence of a Cell element in the OpenXML.
            _row.AppendChild(cell._cell ?? throw new InvalidOperationException($"The cell with reference '{cell.CellReference}' does not have an underlying OpenXML Cell object."));
        }
    }

    public void CellValueChanged(ExcelCell cell)
    {
        // We're going to do nothing here.
    }

    public void CellDeleted(ExcelCell cell)
    {
        // If a cell in this row is deleted, we need to remove it from the Cells collection and also remove it from the underlying OpenXML Row object.
        ExcelCell? cellToRemove = _cells.FirstOrDefault(c => c.CellReference.ColumnName.Equals(cell.CellReference.ColumnName, StringComparison.OrdinalIgnoreCase) && c.CellReference.RowIndex == cell.CellReference.RowIndex);
        if (cellToRemove != null)
        {
            _cells.Remove(cellToRemove);
        }
    }

    public void CellAdded(ExcelCell cell)
    {
        // If a cell is added to this row, we need to add it to the Cells collection and also add it to the underlying OpenXML Row object.
        if (cell.Worksheet != _worksheet)
        {
            throw new InvalidOperationException("The cell being added does not belong to the same worksheet as this row.");
        }

        ExcelCell? existingCell = _cells.FirstOrDefault(c => c.CellReference.ColumnName.Equals(cell.CellReference.ColumnName, StringComparison.OrdinalIgnoreCase) && c.CellReference.RowIndex == cell.CellReference.RowIndex);
        if (existingCell != null)
        {
            throw new InvalidOperationException($"A cell with reference '{cell.CellReference}' already exists in this row.");
        }

        _cells.Add(cell);
    }

    public ExcelWorksheet Worksheet => _worksheet;

    public int RowIndex => _rowIndex;

    public List<ExcelCell> Cells => _cells;

    public void Set(ExcelRow sourceRow)
    {
        ArgumentNullException.ThrowIfNull(sourceRow);

        if (ReferenceEquals(sourceRow, this))
        {
            return;
        }

        // Unregister existing cell values before replacing the row content.
        foreach (ExcelCell existingCell in _cells)
        {
            existingCell.Formula = null;
            existingCell.Set(null);
        }

        _cells.Clear();
        _row.RemoveAllChildren<Cell>();

        foreach (ExcelCell sourceCell in sourceRow.Cells.OrderBy(c => c.CellReference.ColumnIndex))
        {
            string targetReference = $"{sourceCell.CellReference.ColumnName}{RowIndex}";
            ExcelCell targetCell = new ExcelCell(this, new Cell { CellReference = targetReference });
            targetCell.Set(sourceCell);
        }
    }

    public bool IsHidden
    {
        get => _isHidden;
        set
        {
            if (value == _isHidden) return;
            _isHidden = value;
        }
    }

    public void Dispose()
    {
        // Free up any resources used by the ExcelRow object, such as the underlying OpenXML Row object and any ExcelCell objects in the Cells collection.
        _row.RemoveAllChildren<Cell>();
        _row = null!;
        _cells.Clear();
        _worksheet = null!;
        _isHidden = false;
    }

    private readonly int _rowIndex;
    internal Row _row;
    internal ExcelWorksheet _worksheet;
    private bool _isHidden;
    private readonly List<ExcelCell> _cells = new List<ExcelCell>();
}