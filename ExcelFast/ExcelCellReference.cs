namespace ExcelFast;

public sealed class ExcelCellReference
{
    private const int MaxExcelRows = 1_048_576;
    private const int MaxExcelColumns = 16_384;

    public ExcelCellReference(string cellReference, ExcelCell? cell = null)
    {
        ArgumentNullException.ThrowIfNull(cellReference);
        if (!TryParseCore(cellReference, out string? columnName, out int columnIndex, out int rowIndex, out string? sheetName))
        {
            throw new ArgumentException($"Invalid cell reference: '{cellReference}'.", nameof(cellReference));
        }

        ColumnName = ColumnNameFromIndex(columnIndex);
        ColumnIndex = columnIndex;
        RowIndex = rowIndex;
        SheetName = sheetName;
        Cell = cell;
    }

    public ExcelCellReference(int columnIndex, int rowIndex, ExcelCell? cell = null)
    {
        if (columnIndex <= 0 || columnIndex > MaxExcelColumns)
        {
            throw new ArgumentOutOfRangeException(nameof(columnIndex), $"Column index must be between 1 and {MaxExcelColumns}.");
        }
        if (rowIndex <= 0 || rowIndex > MaxExcelRows)
        {
            throw new ArgumentOutOfRangeException(nameof(rowIndex), $"Row index must be between 1 and {MaxExcelRows}.");
        }
        ColumnName = ColumnNameFromIndex((int)columnIndex);
        ColumnIndex = columnIndex;
        RowIndex = rowIndex;
        Cell = cell;
    }
    
    public static bool TryParse(string cellReference, out ExcelCellReference result)
    {
        if (!TryParseCore(cellReference, out string? columnName, out int columnIndex, out int rowIndex, out string? sheetName))
        {
            result = null!;
            return false;
        }

        result = new ExcelCellReference(columnIndex, rowIndex) { SheetName = sheetName };
        return true;
    }

    private static bool TryParseCore(string cellReference, out string? columnName, out int columnIndex, out int rowIndex, out string? sheetName)
    {
        columnName = null;
        columnIndex = 0;
        rowIndex = 0;
        sheetName = null;

        if (string.IsNullOrWhiteSpace(cellReference))
        {
            return false;
        }

        string trimmed = cellReference.Trim();

        // Sheet prefix: 'Sheet Name'!CellRef  or  SheetName!CellRef
        int bangIndex = trimmed.IndexOf('!');
        if (bangIndex > 0)
        {
            string rawSheet = trimmed.Substring(0, bangIndex).Trim();
            if (rawSheet.Length >= 2 && rawSheet[0] == '\'' && rawSheet[rawSheet.Length - 1] == '\'')
            {
                rawSheet = rawSheet.Substring(1, rawSheet.Length - 2);
            }
            sheetName = rawSheet.Length > 0 ? rawSheet : null;
            trimmed = trimmed.Substring(bangIndex + 1).Trim();
        }

        string reference = trimmed.ToUpperInvariant();

        // A1 format: Column letters followed by row numbers (e.g., A1, B2, AA10).
        var a1Match = System.Text.RegularExpressions.Regex.Match(reference, @"^([A-Z]{1,3})([1-9][0-9]{0,6})$");
        if (a1Match.Success)
        {
            columnName = a1Match.Groups[1].Value;

            foreach (char c in columnName)
            {
                columnIndex = columnIndex * 26 + (int)(c - 'A' + 1);
            }

            if (columnIndex == 0 || columnIndex > MaxExcelColumns)
            {
                return false;
            }

            if (!int.TryParse(a1Match.Groups[2].Value, out rowIndex) || rowIndex == 0 || rowIndex > MaxExcelRows)
            {
                return false;
            }

            return true;
        }

        // R1C1 format: Row and column numbers prefixed with 'R' and 'C' (e.g., R1C1, R2C3).
        var r1c1Match = System.Text.RegularExpressions.Regex.Match(reference, @"^R([1-9][0-9]{0,6})C([1-9][0-9]{0,4})$");
        if (!r1c1Match.Success)
        {
            return false;
        }

        if (!int.TryParse(r1c1Match.Groups[1].Value, out rowIndex) || rowIndex == 0 || rowIndex > MaxExcelRows)
        {
            return false;
        }

        if (!int.TryParse(r1c1Match.Groups[2].Value, out columnIndex) || columnIndex == 0 || columnIndex > MaxExcelColumns)
        {
            return false;
        }

        columnName = ColumnNameFromIndex(columnIndex);
        return true;
    }

    private static string ColumnNameFromIndex(int columnIndex)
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

    private static int ColumnIndexFromName(string columnName)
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
        if (SheetName is null)
        {
            return $"{ColumnName}{RowIndex}";
        }

        string sheetPart = SheetName.IndexOfAny(new[] { ' ', '!', '\'' }) >= 0
            ? $"'{SheetName}'"
            : SheetName;
        return $"{sheetPart}!{ColumnName}{RowIndex}";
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
    public ExcelCell? Cell { get; }
}