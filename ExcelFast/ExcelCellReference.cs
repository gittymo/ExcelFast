using System.Text;
using System.Text.RegularExpressions;

namespace ExcelFast;

public sealed class ExcelCellReference
{
    private const int MaxExcelRows = 1_048_576;
    private const int MaxExcelColumns = 16_384;

    public ExcelCellReference(ExcelCell? cell = null)
    {
        ExcelCell resolvedCell = cell ?? throw new ArgumentNullException(nameof(cell));
        _worksheet = resolvedCell.Worksheet;
        Match match = cellRefRegex.Match(resolvedCell._cell!.CellReference!);
        if (!match.Success)
        {
            throw new ArgumentException($"Invalid cell reference: '{cell._cell!.CellReference!}'.", nameof(cell));
        }

        string? parsedSheetName = NormalizeSheetName(match.Groups["sheet"].Value);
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
        string? parsedSheetName = NormalizeSheetName(match.Groups["sheet"].Value);
        string sheetName = string.IsNullOrWhiteSpace(parsedSheetName) ? worksheet.Name : parsedSheetName!;

        ExcelWorksheet targetWorksheet = string.Equals(sheetName, worksheet.Name, StringComparison.OrdinalIgnoreCase)
            ? worksheet
            : worksheet.Document.Worksheets[sheetName];

        if (rowIndex < 1 || rowIndex > MaxExcelRows)
        {
            throw new ArgumentOutOfRangeException(nameof(cellReference), $"Row index must be between 1 and {MaxExcelRows}.");
        }
        
        int columnIndex = ColumnIndexFromName(columnName);
        if (columnIndex < 1 || columnIndex > MaxExcelColumns)
        {
            throw new ArgumentOutOfRangeException(nameof(cellReference), $"Column index must be between 1 and {MaxExcelColumns}.");
        }

        ExcelCell cell = targetWorksheet.GetOrCreateCell(columnIndex, rowIndex);
        return new ExcelCellReference(cell);
    }

    private static string? NormalizeSheetName(string? sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName))
        {
            return null;
        }

        string normalized = sheetName.Trim();
        if (normalized.Length >= 2 && normalized[0] == '\'' && normalized[^1] == '\'')
        {
            normalized = normalized[1..^1].Replace("''", "'");
        }

        return normalized;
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

    public string? Value => Cell.Value?.ToString();
    public string? SheetName { get; private set; }
    public string ColumnName { get; }
    public int ColumnIndex { get; }
    public int RowIndex { get; }
    public bool StaticRow { get; }
    public bool StaticColumn { get; }

    public ExcelCell Cell => ResolveWorksheet().GetOrCreateCell(ColumnIndex, RowIndex);

    private ExcelWorksheet ResolveWorksheet()
    {
        if (string.IsNullOrWhiteSpace(SheetName) || string.Equals(SheetName, _worksheet.Name, StringComparison.OrdinalIgnoreCase))
        {
            return _worksheet;
        }

        return _worksheet.Document.Worksheets[SheetName!];
    }

    private readonly ExcelWorksheet _worksheet;

    private static readonly Regex cellRefRegex = new Regex(@"^(?:(?<sheet>[^!]+)!)?(?<statcol>\$)?(?<column>[A-Z]+)(?<statrow>\$)?(?<row>\d+)$", RegexOptions.IgnoreCase);
}