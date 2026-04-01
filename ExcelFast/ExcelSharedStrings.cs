using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ExcelFast;

public sealed class ExcelSharedStrings
{
    public ExcelSharedStrings(ExcelDocument document)
    {
        _document = document ?? throw new ArgumentNullException(nameof(document));
        _sharedStringTablePart = _document._spreadsheetDocument.WorkbookPart!.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
        _sharedStringTable = _sharedStringTablePart?.SharedStringTable;

        if (_sharedStringTable == null)
        {
            return;
        }

        int index = 0;
        foreach (SharedStringItem item in _sharedStringTable.Elements<SharedStringItem>())
        {
            _sharedStrings.Add(new ExcelSharedString(item.InnerText, index));
            index++;
        }
    }

    public (string value, int? sharedStringIndex) RegisterValue(ExcelCell cell)
    {
        ArgumentNullException.ThrowIfNull(cell);

        // Get the underlying OpenXML Cell object for the provided ExcelCell.
        Cell? openXmlCell = cell._cell ?? 
            throw new InvalidOperationException("The provided cell does not have an underlying OpenXML Cell object.");

        // Check to see if the cell is using a shared string, and if so, we need to get the value from the SharedStringTable based on the index in the cell value.
        if (openXmlCell.DataType != null && openXmlCell.DataType.Value == CellValues.SharedString)
        {
            if (int.TryParse(openXmlCell.CellValue?.Text, out int sharedStringIndex))
            {
                if (_sharedStringTable == null) throw new InvalidOperationException("The document does not contain a SharedStringTable.");
                if (sharedStringIndex < 0 || sharedStringIndex >= _sharedStringTable.Count()) throw new InvalidOperationException($"Invalid shared string index '{sharedStringIndex}' in cell '{cell.CellReference}'.");
                string sharedStringValue = _sharedStringTable.ElementAt(sharedStringIndex).InnerText;

                // Try to find the corresponding ExcelSharedString in the list of shared strings for this cell, and if found, add the cell to the usages of that shared string.
                ExcelSharedString? excelSharedString = _sharedStrings.FirstOrDefault(ss => ss.OriginalIndex == sharedStringIndex);
                if (excelSharedString != null)
                {
                    AddUsage(excelSharedString, cell);
                }
                else
                {
                    excelSharedString = new ExcelSharedString(sharedStringValue, sharedStringIndex);
                    AddUsage(excelSharedString, cell);
                    _sharedStrings.Add(excelSharedString);
                }

                return (sharedStringValue, excelSharedString.OriginalIndex);
            }
            else
            {
                throw new InvalidOperationException($"The cell '{cell.CellReference}' is marked as a shared string but does not contain a valid shared string index.");
            }
        }

        return RegisterValue(cell, openXmlCell.CellValue?.Text);
    }

    public (string value, int? sharedStringIndex) RegisterValue(ExcelCell cell, string? value)
    {
        ArgumentNullException.ThrowIfNull(cell);

        RemoveUsage(cell);

        if (string.IsNullOrEmpty(value))
        {
            return (string.Empty, null);
        }

        // Numeric values are stored directly in cells and do not need a shared string entry.
        if (double.TryParse(value, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out _))
        {
            return (value, null);
        }

        ExcelSharedString? excelSharedString = _sharedStrings.FirstOrDefault(ss => ss.Value == value);
        if (excelSharedString == null)
        {
            excelSharedString = new ExcelSharedString(value, null);
            _sharedStrings.Add(excelSharedString);
        }

        AddUsage(excelSharedString, cell);

        return (excelSharedString.Value, excelSharedString.OriginalIndex);
    }

    public (string value, int? sharedStringIndex) RegisterValue(string? value)
    {
        if (string.IsNullOrEmpty(value)) return (string.Empty, null);

        // Check to see if the provided string value is already in the list of shared strings for this cell, and if so, return the value and index. If not, we can return the value directly without using a shared string.
        ExcelSharedString? excelSharedString = _sharedStrings.FirstOrDefault(ss => ss.Value == value);
        if (excelSharedString == null) {
            excelSharedString = new ExcelSharedString(value, null);
            _sharedStrings.Add(excelSharedString);
        }

        return (excelSharedString.Value, _sharedStrings.IndexOf(excelSharedString));
    }

    public ExcelSharedString this[int index]
    {
        get
        {
            if (index < 0 || index >= _sharedStrings.Count)
            {
                throw new ArgumentOutOfRangeException(nameof(index), $"Index must be between 0 and {_sharedStrings.Count - 1}.");
            }
            return _sharedStrings[index];
        }
    }

    internal void Save()
    {
        if (_sharedStringTablePart == null)
        {
            _sharedStringTablePart = _document._spreadsheetDocument.WorkbookPart!.AddNewPart<SharedStringTablePart>();
            _sharedStringTable = new SharedStringTable();
            _sharedStringTablePart.SharedStringTable = _sharedStringTable;
        }

        // Clear the existing shared strings in the SharedStringTable and repopulate it with the current list of shared strings for this document, but only include those that have more than one usage.
        _sharedStringTable!.RemoveAllChildren<SharedStringItem>();
        int sharedStringIndex = 0;
        foreach (ExcelSharedString excelSharedString in _sharedStrings.Where(ss => ss.Usages.Count > 0))
        {
            SharedStringItem sharedStringItem = new SharedStringItem(new Text(excelSharedString.Value));
            _sharedStringTable.AppendChild(sharedStringItem);
            excelSharedString.OriginalIndex = sharedStringIndex;

            foreach (ExcelCell usage in excelSharedString.Usages)
            {
                usage.SetSharedStringIndex(sharedStringIndex);
            }

            sharedStringIndex++;
        }

        _sharedStringTable.Count = (uint)sharedStringIndex;
        _sharedStringTable.UniqueCount = (uint)sharedStringIndex;
        _sharedStringTable.Save();
    }

    private static void AddUsage(ExcelSharedString sharedString, ExcelCell cell)
    {
        if (!sharedString.Usages.Contains(cell))
        {
            sharedString.Usages.Add(cell);
        }
    }

    private void RemoveUsage(ExcelCell cell)
    {
        foreach (ExcelSharedString sharedString in _sharedStrings)
        {
            sharedString.Usages.Remove(cell);
        }
    }

    public List<ExcelSharedString> Entries => _sharedStrings;

    internal SharedStringTablePart? _sharedStringTablePart;
    internal SharedStringTable? _sharedStringTable;
    private readonly List<ExcelSharedString> _sharedStrings = new List<ExcelSharedString>();
    private ExcelDocument _document;

}