using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ExcelFast;

public sealed class ExcelSharedStrings
{
    public ExcelSharedStrings(ExcelDocument document)
    {
        _document = document ?? throw new ArgumentNullException(nameof(document));
        _sharedStringTablePart = _document._spreadsheetDocument.WorkbookPart?.SharedStringTablePart;
        _sharedStringTable = _sharedStringTablePart?.SharedStringTable;

        if (_sharedStringTable != null)
        {
            foreach (SharedStringItem sharedStringItem in _sharedStringTable.Elements<SharedStringItem>())
            {
                string sharedStringValue = sharedStringItem.InnerText;
                if (!_cellDependencies.ContainsKey(sharedStringValue))
                {
                    _cellDependencies.Add(sharedStringValue, new List<ExcelCell>());
                }
            }
        }
    }

    internal void Save()
    {
        WorkbookPart workbookPart = _document._spreadsheetDocument.WorkbookPart!
            ?? throw new InvalidOperationException("The workbook part is not available.");

        // Reuse the existing shared string table part when present. OpenXML only allows one such part per workbook.
        _sharedStringTablePart = workbookPart.SharedStringTablePart ?? workbookPart.AddNewPart<SharedStringTablePart>();
        _sharedStringTable = new SharedStringTable();
        _sharedStringTablePart.SharedStringTable = _sharedStringTable;

        int sharedStringIndex = 0;
        foreach (string sharedString in _cellDependencies.Keys.Where(ss => _cellDependencies[ss].Count > 0))
        {
            SharedStringItem sharedStringItem = new SharedStringItem(new Text(sharedString));
            _sharedStringTable.AppendChild(sharedStringItem);

            foreach (ExcelCell usage in _cellDependencies[sharedString])
            {
                usage.SetSharedStringIndex(sharedStringIndex);
            }

            sharedStringIndex++;
        }

        _sharedStringTable.Count = (uint)sharedStringIndex;
        _sharedStringTable.UniqueCount = (uint)sharedStringIndex;
        _sharedStringTable.Save();
    }

    public void CellDeleted(ExcelCell cell)
    {
        ArgumentNullException.ThrowIfNull(cell);

        // If the cell has a shared string index, we need to remove this cell from the list of dependencies for that shared string.
        if (cell.SharedStringIndex >= 0 && cell.SharedStringIndex < _cellDependencies.Count)
        {
            List<ExcelCell>? dependencies = _cellDependencies.Values.ElementAt(cell.SharedStringIndex);
            dependencies?.Remove(cell);
        }
    }

    public void CellAdded(ExcelCell cell)
    {
        ArgumentNullException.ThrowIfNull(cell);

        // If the cell has a shared string index, we need to add this cell to the list of dependencies for that shared string.
        if (cell.SharedStringIndex >= 0 && cell.SharedStringIndex < _cellDependencies.Count)
        {
            List<ExcelCell>? dependencies = _cellDependencies.Values.ElementAt(cell.SharedStringIndex);
            if (dependencies != null && !dependencies.Contains(cell))
            {
                dependencies.Add(cell);
            }
        }
    }

    public void CellValueChanged(ExcelCell cell)
    {
        ArgumentNullException.ThrowIfNull(cell);

        // Find the original shared string for this cell, if it exists, and remove this cell from the list of dependencies for that shared string.
        if (cell.SharedStringIndex >= 0)
        {
            List<ExcelCell>? dependencies = _cellDependencies.Values.ElementAt(cell.SharedStringIndex);
            dependencies?.Remove(cell);
        }

        // Next make sure the cell value isn't null or whitespace. If it is, ignore it.
        if (string.IsNullOrWhiteSpace(cell.Value))
        {
            return;
        }

        // Finally, we need to see if there is an existing shared string that matches this cell's value. If so, we need
        // to update the cell's shared string index to point to the existing index. If no shared string exists, add on
        // to the end of the list and update the cell's shared string index to point to the new index.
        int existingIndex = _cellDependencies.Keys.ToList().FindIndex(ss => ss == cell.Value);
        if (existingIndex >= 0)        {
            cell.SetSharedStringIndex(existingIndex);
            _cellDependencies.Values.ElementAt(existingIndex).Add(cell);
        }
        else
        {
            cell.SetSharedStringIndex(_cellDependencies.Count);
            _cellDependencies.Add(cell.Value, new List<ExcelCell> { cell });
        }
    }

    public Dictionary<string, List<ExcelCell>> Entries => _cellDependencies;

    internal SharedStringTablePart? _sharedStringTablePart;
    internal SharedStringTable? _sharedStringTable;
    private Dictionary<string, List<ExcelCell>> _cellDependencies = new Dictionary<string, List<ExcelCell>>();
    private ExcelDocument _document;

}