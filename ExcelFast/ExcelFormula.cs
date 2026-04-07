namespace ExcelFast;

using System.Text;
using DocumentFormat.OpenXml.Spreadsheet;

public sealed class ExcelFormula : IExcelCellListener
{
    public ExcelFormula(ExcelCell cell)
    {
        _cell = cell ?? throw new ArgumentNullException(nameof(cell));

        if (_cell._cell?.CellFormula != null)
        {
            if (_cell._cell.CellFormula.SharedIndex != null)
            {
                Cell? masterCell = _cell.Worksheet._sheetData.Descendants<Cell>()
                    .FirstOrDefault(c => c.CellFormula != null
                        && c.CellFormula.SharedIndex != null
                        && c.CellFormula.SharedIndex.Value == _cell._cell.CellFormula.SharedIndex.Value);

                if (masterCell == null)
                {
                    throw new InvalidOperationException($"The cell '{_cell.CellReference}' is using a shared formula with SharedIndex '{_cell._cell.CellFormula.SharedIndex.Value}' but no master cell was found for that shared formula group.");
                }

                _text = masterCell.CellFormula!.Text;
            }
            else
            {
                _text = _cell._cell.CellFormula.Text;
            }

            _partsCache = string.IsNullOrWhiteSpace(_text)
                ? Array.Empty<ExcelFormulaPartBase>()
                : ParseParts(_text, _cell.Worksheet);

            _formulaChanged = true;
        }
    }

    public string? Text
    {
        get => _text;
        set
        {
            if (string.Equals(value, _text, StringComparison.Ordinal))
            {
                return;
            }

            _text = value;
            _partsCache = string.IsNullOrWhiteSpace(_text)
                ? Array.Empty<ExcelFormulaPartBase>()
                : ParseParts(_text, _cell.Worksheet);

            _formulaChanged = true;
            Recalculate(refreshDependencies: true);
        }
    }

    public string? Value => string.IsNullOrWhiteSpace(_text) ? null : Recalculate();

    public IReadOnlyList<ExcelFormulaPartBase> Parts => _partsCache ??=
        string.IsNullOrWhiteSpace(_text)
            ? Array.Empty<ExcelFormulaPartBase>()
            : ParseParts(_text, _cell.Worksheet);

    public string? Recalculate(bool refreshDependencies = false)
    {
        if (string.IsNullOrWhiteSpace(_text))
        {
            _formulaChanged = false;
            _cell.SetCalculatedValue(null);
            return null;
        }

        if (refreshDependencies || _formulaChanged || _cellDependencies.Count == 0)
        {
            UpdateCellDependencies();
        }

        if (_isEvaluating)
        {
            return _cell._value ?? "#CIRC!";
        }

        try
        {
            _isEvaluating = true;
            string evaluatedValue = ExcelFormulaFunctionPart.EvaluateFormulaParts(Parts);
            _cell.SetCalculatedValue(evaluatedValue);
            _formulaChanged = false;
            return evaluatedValue;
        }
        finally
        {
            _isEvaluating = false;
        }
    }

    internal void Detach()
    {
        foreach (ExcelCell dependency in _cellDependencies)
        {
            dependency.RemoveExcelCellListener(this);
        }

        _cellDependencies.Clear();
    }

    private void UpdateCellDependencies()
    {
        foreach (ExcelCell dependency in _cellDependencies)
        {
            dependency.RemoveExcelCellListener(this);
        }

        _cellDependencies.Clear();

        if (string.IsNullOrWhiteSpace(_text))
        {
            return;
        }

        HashSet<ExcelCell> dependencies = new();
        CollectDependencies(Parts, dependencies);
        dependencies.Remove(_cell);

        _cellDependencies = dependencies.ToList();
        foreach (ExcelCell dependency in _cellDependencies)
        {
            dependency.AddExcelCellListener(this);
        }
    }

    private static void CollectDependencies(IEnumerable<ExcelFormulaPartBase> parts, HashSet<ExcelCell> dependencies)
    {
        foreach (ExcelFormulaPartBase part in parts)
        {
            switch (part)
            {
                case ExcelCellReferencePart { CellReference: not null } cellReferencePart:
                    dependencies.Add(cellReferencePart.CellReference.Cell);
                    break;

                case ExcelCellRangeReferencePart { Value: not null } rangeReferencePart:
                    foreach (ExcelCell cell in EnumerateCells(rangeReferencePart.Value))
                    {
                        dependencies.Add(cell);
                    }
                    break;

                case ICompositeExcelFormulaPart compositePart:
                    CollectDependencies(compositePart.Parts, dependencies);
                    break;
            }
        }
    }

    private static IEnumerable<ExcelCell> EnumerateCells(ExcelCellRangeReference range)
    {
        ExcelWorksheet worksheet = range.StartReference.Cell.Worksheet;
        for (int rowIndex = range.StartReference.RowIndex; rowIndex <= range.EndReference.RowIndex; rowIndex++)
        {
            for (int columnIndex = range.StartReference.ColumnIndex; columnIndex <= range.EndReference.ColumnIndex; columnIndex++)
            {
                yield return worksheet.GetOrCreateCell(columnIndex, rowIndex);
            }
        }
    }

    public void CellValueChanged(ExcelCell cell)
    {
        Recalculate();
    }

    public void CellDeleted(ExcelCell cell)
    {
        Recalculate(refreshDependencies: true);
    }

    public void CellAdded(ExcelCell cell)
    {
        Recalculate(refreshDependencies: true);
    }

    /// <summary>
    /// Parses <paramref name="formula"/> into an ordered list of
    /// <see cref="ExcelFormulaPartBase"/> instances.  The optional leading
    /// <c>=</c> sign is consumed and not emitted as a part.
    /// </summary>
    /// <remarks>
    /// Recognised part types:
    /// <list type="bullet">
    ///   <item><see cref="ExcelFormulaStringConstantPart"/> — <c>"text"</c></item>
    ///   <item><see cref="ExcelFormulaNumberConstantPart"/> — <c>3</c>, <c>1.5E+3</c></item>
    ///   <item><see cref="ExcelCellReferencePart"/> — <c>A1</c>, <c>$B$2</c>, <c>Sheet1!A1</c></item>
    ///   <item><see cref="ExcelCellRangeReferencePart"/> — <c>A1:C10</c>, <c>'My Sheet'!A1:B2</c></item>
    ///   <item><see cref="ExcelFormulaFunctionPart"/> — <c>SUM(A1:A10)</c></item>
    ///   <item><see cref="ExcelFormulaOperatorPart"/> — <c>+</c>, <c>-</c>, <c>&lt;&gt;</c>, etc.</item>
    /// </list>
    /// </remarks>
    public static IReadOnlyList<ExcelFormulaPartBase> ParseParts(string formula, ExcelWorksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(formula);

        var parts = new List<ExcelFormulaPartBase>();
        int i = 0;

        if (i < formula.Length && formula[i] == '=') i++;

        while (i < formula.Length)
        {
            char c = formula[i];

            if (char.IsWhiteSpace(c)) { i++; continue; }

            if (c == '"')
            {
                i++;
                var sb = new StringBuilder();
                while (i < formula.Length)
                {
                    if (formula[i] == '"')
                    {
                        i++;
                        if (i < formula.Length && formula[i] == '"') { sb.Append('"'); i++; }
                        else break;
                    }
                    else
                    {
                        sb.Append(formula[i++]);
                    }
                }
                parts.Add(new ExcelFormulaStringConstantPart(sb.ToString()));
                continue;
            }

            if (char.IsDigit(c) || (c == '.' && i + 1 < formula.Length && char.IsDigit(formula[i + 1])))
            {
                parts.Add(ScanNumber(formula, ref i));
                continue;
            }

            if (char.IsLetter(c) || c == '$' || c == '\'')
            {
                parts.Add(ScanIdentifier(formula, ref i, worksheet));
                continue;
            }

            if (i + 1 < formula.Length)
            {
                string twoChar = formula.Substring(i, 2);
                if (twoChar is "<>" or "<=" or ">=")
                {
                    parts.Add(new ExcelFormulaOperatorPart(twoChar));
                    i += 2;
                    continue;
                }
            }

            if ("+-*/^&=<>(),".IndexOf(c) >= 0)
            {
                parts.Add(new ExcelFormulaOperatorPart(c.ToString()));
                i++;
                continue;
            }

            i++;
        }

        return parts.AsReadOnly();
    }

    private static ExcelFormulaNumberConstantPart ScanNumber(string formula, ref int i)
    {
        int start = i;

        while (i < formula.Length && char.IsDigit(formula[i])) i++;

        if (i < formula.Length && formula[i] == '.')
        {
            i++;
            while (i < formula.Length && char.IsDigit(formula[i])) i++;
        }

        if (i < formula.Length && (formula[i] == 'E' || formula[i] == 'e'))
        {
            i++;
            if (i < formula.Length && (formula[i] == '+' || formula[i] == '-')) i++;
            while (i < formula.Length && char.IsDigit(formula[i])) i++;
        }

        return new ExcelFormulaNumberConstantPart(formula[start..i]);
    }

    private static ExcelFormulaPartBase ScanIdentifier(string formula, ref int i, ExcelWorksheet worksheet)
    {
        int start = i;

        if (formula[i] == '\'')
        {
            i++;
            while (i < formula.Length && formula[i] != '\'') i++;
            if (i < formula.Length) i++;
            if (i < formula.Length && formula[i] == '!') i++;
        }

        while (i < formula.Length && (char.IsLetterOrDigit(formula[i]) || formula[i] == '$' || formula[i] == '!' || formula[i] == ':'))
            i++;

        string identifier = formula[start..i];

        if (i < formula.Length && formula[i] == '(')
        {
            int argsStart = i + 1;
            int depth = 0;

            while (i < formula.Length)
            {
                char ch = formula[i];

                if (ch == '"')
                {
                    i++;
                    while (i < formula.Length)
                    {
                        if (formula[i] == '"') { i++; if (i < formula.Length && formula[i] == '"') i++; else break; }
                        else i++;
                    }
                }
                else if (ch == '(') { depth++; i++; }
                else if (ch == ')') { depth--; i++; if (depth == 0) break; }
                else i++;
            }

            string rawArgs = argsStart < i - 1 ? formula[argsStart..(i - 1)] : string.Empty;
            return new ExcelFormulaFunctionPart(identifier, rawArgs, worksheet);
        }

        if (string.Equals(identifier, "TRUE", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(identifier, "FALSE", StringComparison.OrdinalIgnoreCase))
        {
            return new ExcelFormulaStringConstantPart(identifier.ToUpperInvariant());
        }

        try
        {
            return identifier.Contains(':', StringComparison.Ordinal)
                ? new ExcelCellRangeReferencePart(identifier, worksheet)
                : new ExcelCellReferencePart(identifier, worksheet);
        }
        catch (ArgumentException)
        {
            return new ExcelFormulaStringConstantPart(identifier);
        }
    }

    internal bool _formulaChanged;
    private bool _isEvaluating;
    private string? _text;
    private readonly ExcelCell _cell;
    private IReadOnlyList<ExcelFormulaPartBase>? _partsCache;
    private List<ExcelCell> _cellDependencies = new();
}