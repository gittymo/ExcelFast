namespace ExcelFast;

using DocumentFormat.OpenXml.Spreadsheet;

public sealed class ExcelRows
{
    public ExcelRows(ExcelWorksheet worksheet)
    {
        _worksheet = worksheet ?? throw new ArgumentNullException(nameof(worksheet));
        foreach (Row row in worksheet._sheetData.OfType<Row>())
        {
            ExcelRow excelRow = new ExcelRow(worksheet, row);
            _rowCache[excelRow.RowIndex] = excelRow;
        }
    }

    internal void Save()
    {
        foreach (ExcelRow row in _rowCache.Values)
        {
            row.Save();
        }

        // Remove all existing Row elements from the underlying OpenXML SheetData object.
        _worksheet._sheetData.RemoveAllChildren<Row>();

        // Now add new Row elements to the SheetData in order based on the row indices of the ExcelRow objects in the row cache.
        foreach (ExcelRow row in _rowCache.Values.OrderBy(r => r.RowIndex))
        {
            _worksheet._sheetData.AppendChild(row._row);
        }
    }

    public ExcelRow this[int rowIndex]
    {
        get
        {
            if (rowIndex == 0)
            {
                throw new ArgumentException("Row index must be greater than zero.", nameof(rowIndex));
            }

            if (!_rowCache.TryGetValue(rowIndex, out ExcelRow? result))
            {
                result = new ExcelRow(_worksheet, new Row() { RowIndex = (uint)rowIndex });
                _rowCache[rowIndex] = result;
            }
            return result;
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            this[rowIndex].Set(value);
        }
    }

    public ExcelRow? FirstOrDefault(Func<ExcelRow, bool> predicate)
    {
        return _rowCache.Values.FirstOrDefault(predicate);
    }

    public void Delete(int rowIndex)
    {
        if (rowIndex <= 0)
        {
            throw new ArgumentException("Row index must be greater than zero.", nameof(rowIndex));
        }

        if (_rowCache.TryGetValue(rowIndex, out ExcelRow? row))
        {
            foreach (ExcelCell cell in row.Cells)
            {
                cell.Delete();
            }
            row.Dispose();
            _rowCache.Remove(rowIndex);
        }
    }

    public void Delete(ExcelRow row)
    {
        ArgumentNullException.ThrowIfNull(row);
        Delete(row.RowIndex);
    }

    public ExcelWorksheet Worksheet => _worksheet;

    internal IEnumerable<ExcelRow> Ordered => _rowCache.Values.OrderBy(r => r.RowIndex);

    private readonly Dictionary<int, ExcelRow> _rowCache = new Dictionary<int, ExcelRow>();
    private readonly ExcelWorksheet _worksheet;
}