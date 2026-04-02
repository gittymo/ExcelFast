using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Presentation;

namespace ExcelFast;

public sealed class ExcelCellReference
{
    private const int MaxExcelRows = 1_048_576;
    private const int MaxExcelColumns = 16_384;

    public ExcelCellReference(ExcelCell? cell = null)
    {
        Cell = cell ?? throw new ArgumentNullException(nameof(cell));
        Match match = cellRefRegex.Match(cell._cell!.CellReference!);
        if (!match.Success)
        {
            throw new ArgumentException($"Invalid cell reference: '{cell._cell!.CellReference!}'.", nameof(cell));
        }

        string parsedSheetName = match.Groups["sheet"].Value;
        SheetName = string.IsNullOrWhiteSpace(parsedSheetName) ? null : parsedSheetName;
        ColumnName = match.Groups["column"].Value;
        ColumnIndex = ColumnIndexFromName(ColumnName);
        RowIndex = int.Parse(match.Groups["row"].Value);
        StaticColumn = match.Groups["statcol"].Success;
        StaticRow = match.Groups["statrow"].Success;
        
        if (RowIndex < 1 || RowIndex > MaxExcelRows)
        {
            throw new ArgumentOutOfRangeException(nameof(cell), $"Row index must be between 1 and {MaxExcelRows}.");
        }
        if (ColumnIndex < 1 || ColumnIndex > MaxExcelColumns)
        {            
            throw new ArgumentOutOfRangeException(nameof(cell), $"Column index must be between 1 and {MaxExcelColumns}.");
        }
    }

    public static ExcelCellReference GetExcelCellReference(string cellReference, ExcelWorksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(cellReference);
        ArgumentNullException.ThrowIfNull(worksheet);

        Match match = cellRefRegex.Match(cellReference);
        if (!match.Success)
        {
            throw new ArgumentException($"Invalid cell reference: '{cellReference}'.", nameof(cellReference));
        }

        string columnName = match.Groups["column"].Value;
        int rowIndex = int.Parse(match.Groups["row"].Value);
        string parsedSheetName = match.Groups["sheet"].Value;
        string sheetName = string.IsNullOrWhiteSpace(parsedSheetName) ? worksheet.Name : parsedSheetName;

        worksheet = worksheet.Document.Worksheets[sheetName] ?? 
            throw new ArgumentException($"Worksheet '{sheetName}' not found in the document.", nameof(worksheet));

        if (rowIndex < 1 || rowIndex > MaxExcelRows)
        {
            throw new ArgumentOutOfRangeException(nameof(cellReference), $"Row index must be between 1 and {MaxExcelRows}.");
        }
        
        int columnIndex = ColumnIndexFromName(columnName);
        if (columnIndex < 1 || columnIndex > MaxExcelColumns)
        {
            throw new ArgumentOutOfRangeException(nameof(cellReference), $"Column index must be between 1 and {MaxExcelColumns}.");
        }

        ExcelCell cell = worksheet.GetOrCreateCell(columnIndex, rowIndex);
        return new ExcelCellReference(cell);
    }

    public static string ColumnNameFromIndex(int columnIndex)
    {
        string columnName = string.Empty;
        int index = columnIndex;

        while (index > 0)
        {
            index--;
            columnName = (char)('A' + (index % 26)) + columnName;
            index /= 26;
        }

        return columnName;
    }

    public static int ColumnIndexFromName(string columnName)
    {
        int columnIndex = 0;
        foreach (char c in columnName)
        {
            if (c < 'A' || c > 'Z')
            {
                throw new ArgumentException($"Invalid column name: '{columnName}'.", nameof(columnName));
            }
            columnIndex = columnIndex * 26 + (int)(c - 'A' + 1);
        }
        return columnIndex;
    }

    public override string ToString()
    {
        StringBuilder sb = new StringBuilder();
        if (!string.IsNullOrEmpty(SheetName))
        {
            if (SheetName.IndexOfAny(new[] { ' ', '!', '\'' }) >= 0)
            {
                sb.Append('\'').Append(SheetName.Replace("'", "''")).Append('\'').Append('!');
            }
            else            {
                sb.Append(SheetName).Append('!');
            }
        }
        if (StaticColumn) sb.Append('$');
        sb.Append(ColumnName);
        if (StaticRow) sb.Append('$');
        sb.Append(RowIndex);
        return sb.ToString();
    }

    public override bool Equals(object? obj)
    {
        if (obj is ExcelCellReference other)
        {
            return ColumnName == other.ColumnName
                && RowIndex == other.RowIndex
                && string.Equals(SheetName, other.SheetName, StringComparison.OrdinalIgnoreCase);
        }

        if (obj is string str)
        {
            return ToString().Equals(str, StringComparison.OrdinalIgnoreCase);
        }
        return false;
    }

    public static bool operator ==(ExcelCellReference left, ExcelCellReference right)
    {
        return left.Equals(right);
    }

    public static bool operator !=(ExcelCellReference left, ExcelCellReference right)
    {
        return !left.Equals(right);
    }

    public static bool operator ==(ExcelCellReference left, string right)
    {
        return left.Equals(right);
    }

    public static bool operator !=(ExcelCellReference left, string right)
    {
        return !left.Equals(right);
    }

    public override int GetHashCode()
    {
        return HashCode.Combine(ColumnName, RowIndex, SheetName?.ToUpperInvariant());
    }

    public string? Value => Cell?.Value?.ToString();
    public string? SheetName { get; private set; }
    public string ColumnName { get; }
    public int ColumnIndex { get; }
    public int RowIndex { get; }
    public bool StaticRow { get; }
    public bool StaticColumn { get; }

    public ExcelCell Cell { get; }

    private static readonly Regex cellRefRegex = new Regex(@"^(?:(?<sheet>[^!]+)!)?(?<statcol>\$)?(?<column>[A-Z]+)(?<statrow>\$)?(?<row>\d+)$", RegexOptions.IgnoreCase);
}