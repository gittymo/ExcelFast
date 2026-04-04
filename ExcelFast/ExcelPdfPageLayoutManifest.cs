namespace ExcelFast;

public sealed class ExcelPdfPageLayoutManifest
{
    private readonly List<ExcelPdfWorksheetLayout> _worksheets = new();

    public IReadOnlyList<ExcelPdfWorksheetLayout> Worksheets => _worksheets;

    public ExcelPdfPageLayoutManifest AddWorksheet(string worksheetName, params string[] pageEndColumns)
    {
        _worksheets.Add(new ExcelPdfWorksheetLayout(worksheetName, pageEndColumns));
        return this;
    }

    internal IReadOnlyList<ExcelPdfWorksheetLayout> GetResolvedLayouts(ExcelDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);

        if (_worksheets.Count > 0)
        {
            return _worksheets;
        }

        var layouts = new List<ExcelPdfWorksheetLayout>();
        for (int i = 0; i < document.Worksheets.Count; i++)
        {
            layouts.Add(new ExcelPdfWorksheetLayout(document.Worksheets[i].Name));
        }

        return layouts;
    }
}

public sealed class ExcelPdfWorksheetLayout
{
    private readonly List<string> _pageEndColumns;
    private readonly List<int> _pageEndColumnIndexes;

    public ExcelPdfWorksheetLayout(string worksheetName, params string[] pageEndColumns)
    {
        if (string.IsNullOrWhiteSpace(worksheetName))
        {
            throw new ArgumentException("Worksheet name cannot be null, empty, or whitespace.", nameof(worksheetName));
        }

        WorksheetName = worksheetName;
        _pageEndColumns = (pageEndColumns ?? Array.Empty<string>())
            .Where(static column => !string.IsNullOrWhiteSpace(column))
            .Select(NormalizeColumnName)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(static column => ExcelCellReference.ColumnIndexFromName(column))
            .ToList();

        _pageEndColumnIndexes = _pageEndColumns
            .Select(ExcelCellReference.ColumnIndexFromName)
            .ToList();
    }

    public string WorksheetName { get; }

    public IReadOnlyList<string> PageEndColumns => _pageEndColumns;

    internal IReadOnlyList<int> PageEndColumnIndexes => _pageEndColumnIndexes;

    private static string NormalizeColumnName(string columnName)
    {
        string normalized = columnName.Trim().ToUpperInvariant();
        _ = ExcelCellReference.ColumnIndexFromName(normalized);
        return normalized;
    }
}
