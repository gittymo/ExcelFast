namespace ExcelFast;

using System.Linq;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Packaging;

public sealed class ExcelWorksheet : IExcelCellListener
{
    public ExcelWorksheet(ExcelDocument doc, Sheet sheet, WorksheetPart worksheetPart)
    {
        ArgumentNullException.ThrowIfNull(doc);
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(worksheetPart);

        _document = doc;
        _name = sheet.Name!;
        _worksheetPart = worksheetPart;
        _sheet = sheet;

        _worksheet = worksheetPart.Worksheet ?? throw new InvalidOperationException("The worksheet part does not contain a worksheet.");
        _sheetData = _worksheet.GetFirstChild<SheetData>() ?? throw new InvalidOperationException("The worksheet does not contain any sheet data.");
        
        _rows = new ExcelRows(this);
    }

    public ExcelWorksheet(ExcelDocument doc, string name)
    {
        ArgumentNullException.ThrowIfNull(doc);
        if (!IsValidWorksheetName(name, doc.Worksheets)) throw new ArgumentException($"Invalid worksheet name: '{name}'.", nameof(name));

        _document = doc;
        _name = name;

        // Create a new worksheet part and add it to the document.
        _worksheetPart = doc._spreadsheetDocument!.WorkbookPart!.AddNewPart<WorksheetPart>();
        _worksheet = new Worksheet();
        _sheetData = new SheetData();
        _worksheet.AppendChild(_sheetData);
        _worksheetPart.Worksheet = _worksheet;

        // Create a new sheet and add it to the workbook.
        uint sheetId = doc.Worksheets.Count > 0 ? doc.Worksheets.Max(ws => ws._sheet.SheetId!.Value) + 1 : 1;
        _sheet = new Sheet() { Name = name, SheetId = sheetId, Id = doc._spreadsheetDocument!.WorkbookPart!.GetIdOfPart(_worksheetPart) };
        doc._spreadsheetDocument!.WorkbookPart!.Workbook!.Sheets!.AppendChild(_sheet);

        _rows = new ExcelRows(this);
    }

    public string Name => _name;

    /// <summary>
    /// Determines if the provided worksheet name is valid according to Excel's naming rules and that the name does not conflict with
    /// existing worksheets in the document.
    /// </summary>
    /// <param name="name">The name of the worksheet to validate.</param>
    /// <param name="worksheets">The collection of existing worksheets in the document.</param>
    /// <param name="checkExistingNames">Whether to check if the name already exists in the document.</param>
    /// <returns>True if the name is valid; otherwise, false.</returns>
    internal static bool IsValidWorksheetName(string name, ExcelWorksheets worksheets, bool checkExistingNames = true)
    {
        // Check if the name is null, empty, or whitespace.
        if (string.IsNullOrWhiteSpace(name)) return false;

        // Check if the name is longer than 31 characters.
        if (name.Length > 31) return false;

        // Check if the name is 'History' or 'My Data' (case-insensitive).
        if (string.Equals(name, "History", StringComparison.OrdinalIgnoreCase) || string.Equals(name, "My Data", StringComparison.OrdinalIgnoreCase)) return false;

        // Check if the name contains any of the following characters: \ / ? * [ ] :
        if (name.IndexOfAny(new char[] { '\\', '/', '?', '*', '[', ']', ':' }) >= 0) return false;

        // Check if the name starts or ends with an apostrophe, or contains consecutive apostrophes.
        if (name.StartsWith("'") || name.EndsWith("'") || name.Contains("''")) return false;

        // Check if the name is already used by another worksheet in the same document.
        if (checkExistingNames && worksheets.Any(ws => ws.Name == name)) return false;

        return true;
    }
    
    public ExcelDocument Document => _document;

    public ExcelRows Rows => _rows;

    public ExcelRow this[int rowIndex]
    {
        get => _rows[rowIndex];
        set => _rows[rowIndex] = value;
    }

    public dynamic this[string cellReference]
    {
        get
        {
            // Determine if the cell reference is a range reference (contains a colon) or a single cell reference, and return the appropriate object.
            if (cellReference.Contains(':'))            {
                return GetOrCreateRange(cellReference);
            }
            return GetOrCreateCell(cellReference);
        }
        set
        {
            // Determine if the cell reference is a range reference (contains a colon) or a single cell reference, and set the value on the appropriate object.
            if (cellReference.Contains(':'))            {
                GetOrCreateRange(cellReference).Set(value);
                return;
            }
            GetOrCreateCell(cellReference).Set(value);
        }
    }

    public dynamic this[string columnName, int rowIndex]
    {
        get
        {
            string cellReference = $"{columnName}{rowIndex}";
            return GetOrCreateCell(cellReference);
        }
        set
        {
            string cellReference = $"{columnName}{rowIndex}";
            GetOrCreateCell(cellReference).Set(value);
        }
    }

    private ExcelCell GetOrCreateCell(string cellReference)
    {
        if (string.IsNullOrWhiteSpace(cellReference))
        {
            throw new ArgumentException("Cell reference cannot be null, empty, or whitespace.", nameof(cellReference));
        }

        ExcelCellReference parsedReference = ExcelCellReference.GetExcelCellReference(cellReference, this);
        if (parsedReference.SheetName is not null && !string.Equals(parsedReference.SheetName, Name, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException($"Cell reference '{cellReference}' points to worksheet '{parsedReference.SheetName}', but this worksheet is '{Name}'.", nameof(cellReference));
        }

        return parsedReference.Cell;
    }

    private ExcelCellRangeReference GetOrCreateRange(string rangeReference)
    {
        if (string.IsNullOrWhiteSpace(rangeReference))
        {
            throw new ArgumentException("Range reference cannot be null, empty, or whitespace.", nameof(rangeReference));
        }

        if (_rangeCache.TryGetValue(rangeReference, out ExcelCellRangeReference? cachedRange))
        {
            return cachedRange;
        }

        ExcelCellRangeReference newRange = ExcelCellRangeReference.GetExcelCellRangeReference(rangeReference, this);
        _rangeCache[rangeReference] = newRange;
        return newRange;
    }

    internal ExcelCell GetOrCreateCell(int columnIndex, int rowIndex)
    {
        if (columnIndex < 1 || columnIndex > 16_384)
        {
            throw new ArgumentOutOfRangeException(nameof(columnIndex), $"Column index must be between 1 and 16,384.");
        }
        if (rowIndex < 1 || rowIndex > 1_048_576)
        {
            throw new ArgumentOutOfRangeException(nameof(rowIndex), $"Row index must be between 1 and 1,048,576.");
        }

        string columnName = ExcelCellReference.ColumnNameFromIndex(columnIndex);
        string normalizedReference = $"{columnName}{rowIndex}";

        if (_cellCache.TryGetValue(normalizedReference, out ExcelCell? cachedCell))
        {
            return cachedCell;
        }

        ExcelRow row = _rows[rowIndex];
        ExcelCell? existingCell = row.Cells.FirstOrDefault(c => c.CellReference.ColumnIndex == columnIndex);
        if (existingCell != null)
        {
            _cellCache[normalizedReference] = existingCell;
            return existingCell;
        }

        ExcelCell newCell = new ExcelCell(row, new Cell { CellReference = normalizedReference });
        return newCell;
    }

    internal void Save()
    {
        // Call the Save method on each ExcelRow object to save any changes back to the underlying OpenXML Row objects.
        _rows.Save();
        // Finally, save the worksheet itself to ensure all changes are persisted back to the underlying OpenXML objects.
        _worksheet.Save();
    }

    public void CellValueChanged(ExcelCell cell)
    {
        // When a cell value changes, we need to update the cell value cache with the new value for that cell.
        string normalizedReference = $"{cell.CellReference.ColumnName}{cell.CellReference.RowIndex}";
        _cellValueCache[normalizedReference] = cell.Value;
        _cellCache[normalizedReference] = cell;
        // Update the cell range caches for any ranges that include this cell.
        foreach (ExcelCellRangeReference range in _rangeCache.Values)
        {
            if (range.IsInRange(cell))
            {
                range.UpdateCellValue(cell);
            }
        }
    }

    public void CellDeleted(ExcelCell cell)
    {
        // When a cell is deleted, we need to remove it from the cell cache and set its value to null in the cell value cache.
        string normalizedReference = $"{cell.CellReference.ColumnName}{cell.CellReference.RowIndex}";
        _cellValueCache.Remove(normalizedReference);
        _cellCache.Remove(normalizedReference);
        // Update the cell range caches for any ranges that include this cell so that they can remove references to this cell.
        foreach (ExcelCellRangeReference range in _rangeCache.Values)
        {
            if (range.IsInRange(cell))
            {
                range.RemoveCell(cell);
            }
        }
    }

    public void CellAdded(ExcelCell cell)
    {
        // When a cell is added, we need to add it to the cell cache and set its value in the cell value cache.
        string normalizedReference = $"{cell.CellReference.ColumnName}{cell.CellReference.RowIndex}";
        _cellValueCache[normalizedReference] = cell.Value;
        _cellCache[normalizedReference] = cell;
        // Update the cell range caches for any ranges that include this cell so that they can add references to this cell.
        foreach (ExcelCellRangeReference range in _rangeCache.Values)
        {
            if (range.IsInRange(cell))
            {
                range.AddCell(cell);
            }
        }
    }

    private string _name;

    internal readonly ExcelRows _rows;
    
    private ExcelDocument _document;
    internal WorksheetPart _worksheetPart;
    internal Worksheet _worksheet;
    internal Sheet _sheet;
    internal SheetData _sheetData;
    internal Dictionary<string, string?> _cellValueCache = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
    internal Dictionary <string, ExcelCell> _cellCache = new Dictionary<string, ExcelCell>(StringComparer.OrdinalIgnoreCase);
    internal Dictionary<string, ExcelCellRangeReference> _rangeCache = new Dictionary<string, ExcelCellRangeReference>(StringComparer.OrdinalIgnoreCase);
}