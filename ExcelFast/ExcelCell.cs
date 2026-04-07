namespace ExcelFast;

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;

public sealed class ExcelCell
{
    public ExcelCell(ExcelRow row, Cell cell)
    {
        _worksheet = row.Worksheet ?? throw new ArgumentNullException(nameof(row.Worksheet));
        _row = row ?? throw new ArgumentNullException(nameof(row));
        _cell = cell ?? throw new ArgumentNullException(nameof(cell));
        _cellReference = new ExcelCellReference(this);
        _formula = cell.CellFormula != null ? new ExcelFormula(this) : null;
        InitializeFromOpenXmlCell();

        // Add the row as a cell listener so that it can be notified if this cell is deleted.
        AddExcelCellListener(_row);

        // Add the worksheet as a cell listener so that it can update the cell values cache when the
        // cell value changes or the cell is deleted.
        AddExcelCellListener(_worksheet);

        // Add the main document as a cell listener too, so that we can update the shared strings cache.
        AddExcelCellListener(_worksheet.Document);

        // Trigger the listeners with a CellAdded event.
        foreach (IExcelCellListener listener in _listeners)
        {
            listener.CellAdded(this);
        }
    }

    public ExcelWorksheet Worksheet => _worksheet;

    public ExcelCellReference CellReference => _cellReference;

    public string? Value
    {
        get => _value;
        set => Set(value);
    }

    public void Set(object? value)
    {
        if (!string.IsNullOrWhiteSpace(_formula?.Text))
        {
            throw new InvalidOperationException("Cannot set the value of a cell that has a formula. Clear the formula first.");
        }

        if (value is ExcelCell sourceCell)
        {
            CopyFromCell(sourceCell);
            return;
        }

        string? textValue = value switch
        {
            null => null,
            IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString()
        };

        // Trigger listeners with a CellValueChanged event if the value is changing.
        if (textValue != _value)
        {
            _value = textValue;
            foreach (IExcelCellListener listener in _listeners) {
                listener.CellValueChanged(this);
            }
        }
    }

    public T? Get<T>()
    {
        if (typeof(T) == typeof(string))
        {
            return (T?)(object?)_value;
        }

        if (typeof(T) == typeof(ExcelCell))
        {
            return (T?)(object?)this;
        }

        if (string.IsNullOrWhiteSpace(_value))
        {
            return default;
        }

        object converted = typeof(T) switch
        {
            var t when t == typeof(double) => double.Parse(_value, NumberStyles.Any, CultureInfo.InvariantCulture),
            var t when t == typeof(float) => float.Parse(_value, NumberStyles.Any, CultureInfo.InvariantCulture),
            var t when t == typeof(decimal) => decimal.Parse(_value, NumberStyles.Any, CultureInfo.InvariantCulture),
            _ => Convert.ChangeType(_value, typeof(T), CultureInfo.InvariantCulture)
        };

        return (T)converted;
    }

    public ExcelFormula? Formula {
        get => _formula;
        set
        {
            if (value == _formula) return;
            _formula = value;
        }
    }

    public void Delete()
    {
        // Inform all cell listeners that this cell is being deleted.
        _listeners.ForEach(listener => listener.CellDeleted(this));
        _cell = null;
    }

    internal void Save()
    {
        // If the cell doesn't already have an underlying OpenXML Cell object, we need to create one.
        _cell ??= new Cell() { CellReference = _cellReference.ToString() };

        // Next we need to determine the cell's data type from its value. If the value is null or empty, we can leave the data type as null (which means "General" in Excel). If the value is a string, we need to check if it already exists in the SharedStringTable of the document, and if so, we need to set the cell's data type to "SharedString" and set the cell value to the index of the string in the SharedStringTable. If the value is not a string, we can set the cell value directly and leave the data type as null.
        if (string.IsNullOrEmpty(_value))
        {
            _cell.DataType = null;
            _cell.CellValue = null;
        }
        else
        {
            if (_sharedStringIndex != null)
            {
                _cell.DataType = CellValues.SharedString;
                _cell.CellValue = new CellValue(_sharedStringIndex.ToString()!);
            }
            else
            {
                _cell.DataType = null;
                _cell.CellValue = new CellValue(_value);
            }
        }

        if (string.IsNullOrWhiteSpace(_formula?.Text))
        {
            _cell.CellFormula = null;
        }
        else
        {
            string formulaText = _formula.Text!;
            if (formulaText.StartsWith("=", StringComparison.Ordinal))
            {
                formulaText = formulaText[1..];
            }

            _cell.CellFormula = new CellFormula(formulaText);
        }
    }

    internal void SetSharedStringIndex(int? sharedStringIndex)
    {
        _sharedStringIndex = sharedStringIndex;
    }

    private void InitializeFromOpenXmlCell()
    {
        if (_cell == null)
        {
            return;
        }

        string? rawValue = _cell.CellValue?.Text;
        CellValues? dataType = _cell.DataType?.Value;

        if (dataType == CellValues.SharedString)
        {
            if (int.TryParse(rawValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sharedStringIndex))
            {
                _sharedStringIndex = sharedStringIndex;
                if (sharedStringIndex >= 0 && sharedStringIndex < _worksheet.Document.SharedStrings.Entries.Count)
                {
                    _value = _worksheet.Document.SharedStrings.Entries.ElementAt(sharedStringIndex).Key;
                    return;
                }
            }

            _value = rawValue;
            return;
        }

        if (dataType == CellValues.InlineString)
        {
            _value = _cell.InlineString?.InnerText ?? rawValue;
            return;
        }

        if (dataType == CellValues.Boolean)
        {
            _value = rawValue switch
            {
                "0" => bool.FalseString,
                "1" => bool.TrueString,
                _ => rawValue
            };
            return;
        }

        _value = rawValue;
    }

    private void CopyFromCell(ExcelCell sourceCell)
    {
        ArgumentNullException.ThrowIfNull(sourceCell);

        // If the cell we are copying from is the same as the cell we are copying to, then we don't need to do anything.
        if (sourceCell == this) {
            return;
        }

        // Copy the value from the source cell to this cell.
        Value = sourceCell.Value;

        if (string.IsNullOrWhiteSpace(sourceCell.Formula?.Text))
        {
            Formula = null;
            return;
        }

        string remappedFormula = RemapFormulaReferences(
            sourceCell.Formula!.Text!,
            sourceCell.CellReference,
            CellReference);

        var formula = new ExcelFormula(this)
        {
            Text = remappedFormula
        };

        Formula = formula;
    }

    public static implicit operator double(ExcelCell cell)
    {
        ArgumentNullException.ThrowIfNull(cell);

        if (string.IsNullOrWhiteSpace(cell._value))
        {
            return 0d;
        }

        return double.Parse(cell._value, NumberStyles.Any, CultureInfo.InvariantCulture);
    }

    public static implicit operator string?(ExcelCell cell)
    {
        ArgumentNullException.ThrowIfNull(cell);
        return cell._value;
    }

    public void AddExcelCellListener(IExcelCellListener listener)
    {
        ArgumentNullException.ThrowIfNull(listener);
        if (!_listeners.Contains(listener))
        {
            _listeners.Add(listener);
        }
    }

    public int SharedStringIndex => _sharedStringIndex ?? -1;

    private static string RemapFormulaReferences(string formula, ExcelCellReference source, ExcelCellReference target)
    {
        if (string.IsNullOrWhiteSpace(formula))
        {
            return formula;
        }

        int rowOffset = target.RowIndex - source.RowIndex;
        int colOffset = target.ColumnIndex - source.ColumnIndex;
        if (rowOffset == 0 && colOffset == 0)
        {
            return formula;
        }

        var result = new StringBuilder(formula.Length + 8);
        bool insideString = false;
        int segmentStart = 0;

        for (int i = 0; i < formula.Length; i++)
        {
            if (formula[i] != '"')
            {
                continue;
            }

            if (!insideString)
            {
                if (i > segmentStart)
                {
                    result.Append(RemapReferencesInSegment(formula[segmentStart..i], rowOffset, colOffset));
                }

                insideString = true;
                result.Append('"');
                segmentStart = i + 1;
                continue;
            }

            if (i + 1 < formula.Length && formula[i + 1] == '"')
            {
                result.Append(formula, segmentStart, i - segmentStart + 2);
                i++;
                segmentStart = i + 1;
                continue;
            }

            result.Append(formula, segmentStart, i - segmentStart);
            result.Append('"');
            insideString = false;
            segmentStart = i + 1;
        }

        if (segmentStart < formula.Length)
        {
            string tail = formula[segmentStart..];
            result.Append(insideString ? tail : RemapReferencesInSegment(tail, rowOffset, colOffset));
        }

        return result.ToString();
    }

    private static string RemapReferencesInSegment(string segment, int rowOffset, int colOffset)
    {
        if (string.IsNullOrEmpty(segment))
        {
            return segment;
        }

        return CellReferenceRegex.Replace(segment, match =>
        {
            string sheetPrefix = match.Groups["sheet"].Success ? match.Groups["sheet"].Value : string.Empty;
            bool isColumnAbsolute = match.Groups["colAbs"].Value.Length > 0;
            bool isRowAbsolute = match.Groups["rowAbs"].Value.Length > 0;

            int originalColumnIndex = ColumnNameToIndex(match.Groups["col"].Value);
            int originalRowIndex = int.Parse(match.Groups["row"].Value, CultureInfo.InvariantCulture);

            int newColumnIndex = isColumnAbsolute ? originalColumnIndex : originalColumnIndex + colOffset;
            int newRowIndex = isRowAbsolute ? originalRowIndex : originalRowIndex + rowOffset;

            if (newColumnIndex < 1 || newColumnIndex > MaxExcelColumns || newRowIndex < 1 || newRowIndex > MaxExcelRows)
            {
                return match.Value;
            }

            string newColumnName = ColumnIndexToName(newColumnIndex);
            string columnPart = isColumnAbsolute ? "$" + newColumnName : newColumnName;
            string rowPart = isRowAbsolute ? "$" + newRowIndex.ToString(CultureInfo.InvariantCulture) : newRowIndex.ToString(CultureInfo.InvariantCulture);
            return $"{sheetPrefix}{columnPart}{rowPart}";
        });
    }

    private static int ColumnNameToIndex(string columnName)
    {
        int columnIndex = 0;
        foreach (char c in columnName.ToUpperInvariant())
        {
            columnIndex = (columnIndex * 26) + (c - 'A' + 1);
        }

        return columnIndex;
    }

    private static string ColumnIndexToName(int columnIndex)
    {
        var columnName = new StringBuilder();
        int index = columnIndex;

        while (index > 0)
        {
            index--;
            columnName.Insert(0, (char)('A' + (index % 26)));
            index /= 26;
        }

        return columnName.ToString();
    }

    private const int MaxExcelRows = 1_048_576;
    private const int MaxExcelColumns = 16_384;

    private static readonly Regex CellReferenceRegex = new Regex(
        @"(?<![A-Z0-9_])(?<sheet>(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(?<colAbs>\$?)(?<col>[A-Z]{1,3})(?<rowAbs>\$?)(?<row>[1-9][0-9]{0,6})",
        RegexOptions.Compiled | RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

    internal Cell? _cell;
    private ExcelCellReference _cellReference;
    private ExcelRow _row;
    internal string? _value;
    private int? _sharedStringIndex;
    private ExcelFormula? _formula;
    private ExcelWorksheet _worksheet;
    private List<IExcelCellListener> _listeners = new List<IExcelCellListener>();
}