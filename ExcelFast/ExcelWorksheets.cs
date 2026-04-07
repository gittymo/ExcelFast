namespace ExcelFast;

using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Packaging;

public sealed class ExcelWorksheets
{
    public ExcelWorksheets(ExcelDocument document, SpreadsheetDocument spreadsheetDocument)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(spreadsheetDocument);

        _workbookPart = spreadsheetDocument.WorkbookPart ?? 
            throw new InvalidOperationException("The document does not contain a workbook part.");
        _sheets = _workbookPart.Workbook?.Sheets ?? 
            throw new InvalidOperationException("The workbook does not contain any sheets.");
        _document = document;
        _document._worksheets = this;

        // Create an ExcelWorksheet for each sheet in the workbook and store it in the dictionary.
        // NOTE: Sheets that do not have a valid Id or Name are skipped, as they cannot be accessed or identified.
        foreach (Sheet sheet in _sheets.OfType<Sheet>())
        {
            if (sheet.Id == null || sheet.Name == null) continue;
            WorksheetPart worksheetPart = _workbookPart.GetPartById(sheet.Id!) as WorksheetPart ?? throw new InvalidOperationException($"The sheet '{sheet.Name}' does not have a valid worksheet part.");
            _worksheets[sheet.Name!] = new ExcelWorksheet(document, sheet, worksheetPart);
        }
    }

    // Override the Any method to check if a worksheet with the specified name exists in the collection.
    public bool Any(Func<ExcelWorksheet, bool> predicate)
    {        
        ArgumentNullException.ThrowIfNull(predicate);
        return _worksheets.Values.Any(predicate);
    }

    // Return the maximum value from the collection based on the provided selector.
    public T Max<T>(Func<ExcelWorksheet, T> selector) where T : IComparable<T>
    {
        ArgumentNullException.ThrowIfNull(selector);
        return _worksheets.Values.Max(selector) ?? throw new InvalidOperationException("The collection is empty.");
    }

    public ExcelWorksheet this[string name]
    {
        get
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException("Worksheet name cannot be null, empty, or whitespace.", nameof(name));
            }

            if (!_worksheets.TryGetValue(name, out ExcelWorksheet? worksheet))
            {
                throw new ArgumentException($"No worksheet with the name '{name}' exists in the document.", nameof(name));
            }
            return worksheet;
        }
    }

    public ExcelWorksheet this[int index]
    {
        get
        {
            if (index < 0 || index >= _worksheets.Count)
            {
                throw new ArgumentOutOfRangeException(nameof(index), $"Index must be between 0 and {_worksheets.Count - 1}.");
            }
            return _worksheets.Values.ElementAt(index);
        }
    }

    public ExcelDocument Document => _document;

    public int Count => _worksheets.Count;

    public ExcelWorksheet Add(string name)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            throw new ArgumentException("Worksheet name cannot be null, empty, or whitespace.", nameof(name));
        }

        if (_worksheets.ContainsKey(name))
        {
            throw new ArgumentException($"A worksheet with the name '{name}' already exists in the document.", nameof(name));
        }

        ExcelWorksheet newWorksheet = new ExcelWorksheet(_document, name);
        _worksheets[name] = newWorksheet;
        return newWorksheet;
    }

    internal void Save()
    {
        // Tell all worksheets to save their changes back to the underlying OpenXML objects.
        foreach (ExcelWorksheet worksheet in _worksheets.Values) {
            worksheet.Save();
        }
    }

    private readonly Dictionary<string, ExcelWorksheet> _worksheets = 
        new Dictionary<string, ExcelWorksheet>(StringComparer.OrdinalIgnoreCase);

    private Sheets _sheets;
    private WorkbookPart _workbookPart;
    private ExcelDocument _document;
}