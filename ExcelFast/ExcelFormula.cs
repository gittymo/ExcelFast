namespace ExcelFast;

using System.Text;
using DocumentFormat.OpenXml.Spreadsheet;

public sealed class ExcelFormula
{
    public ExcelFormula(ExcelCell cell)
    {
        _cell = cell ?? throw new ArgumentNullException(nameof(cell));

        // We need to get the cell formula from the underlying OpenXML cell.
        if (_cell._cell?.CellFormula != null)
        {
            // We need to determine if the cell is using a shared formula, and if so, we need to get the formula from the master cell of the shared formula group.
            if (_cell._cell.CellFormula.SharedIndex != null)
            {
                // Get the master cell for the shared formula group based on the SharedIndex value in the cell formula.
                Cell? masterCell = _cell.Worksheet._sheetData.Descendants<Cell>()
                    .FirstOrDefault(c => c.CellFormula != null && c.CellFormula.SharedIndex != null && c.CellFormula.SharedIndex.Value == _cell._cell.CellFormula.SharedIndex.Value);
                if (masterCell != null)
                {
                    _text = masterCell.CellFormula!.Text;
                }
                else
                {
                    throw new InvalidOperationException($"The cell '{_cell.CellReference}' is using a shared formula with SharedIndex '{_cell._cell.CellFormula.SharedIndex.Value}' but no master cell was found for that shared formula group.");
                }
            } else
            {
                _text = _cell._cell.CellFormula.Text;
                _partsCache = string.IsNullOrWhiteSpace(_text) ? Array.Empty<ExcelFormulaPartBase>() : ParseParts(_text, _cell.Worksheet);
            }
        }
    }

    public string? Text
    {
        get => _text;
        set
        {
            if (string.Equals(value, _text, StringComparison.Ordinal)) return;
            _text = value;
            _partsCache = string.IsNullOrWhiteSpace(_text) ? Array.Empty<ExcelFormulaPartBase>() : ParseParts(_text, _cell.Worksheet);
            _formulaChanged = true;
        }
    }

    private void UpdateCellDependencies()
    {
        if (!_formulaChanged) return;
        if (string.IsNullOrWhiteSpace(_text)) return;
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

        // Consume optional leading '='
        if (i < formula.Length && formula[i] == '=') i++;

        while (i < formula.Length)
        {
            char c = formula[i];

            if (char.IsWhiteSpace(c)) { i++; continue; }

            // String constant: "text" with doubled-quote escape ("" → ")
            if (c == '"')
            {
                i++; // skip opening "
                var sb = new StringBuilder();
                while (i < formula.Length)
                {
                    if (formula[i] == '"')
                    {
                        i++;
                        if (i < formula.Length && formula[i] == '"') { sb.Append('"'); i++; } // escaped "
                        else break; // closing "
                    }
                    else
                    {
                        sb.Append(formula[i++]);
                    }
                }
                parts.Add(new ExcelFormulaStringConstantPart(sb.ToString()));
                continue;
            }

            // Number: digit, or a decimal point followed by a digit
            if (char.IsDigit(c) || (c == '.' && i + 1 < formula.Length && char.IsDigit(formula[i + 1])))
            {
                parts.Add(ScanNumber(formula, ref i));
                continue;
            }

            // Identifier: cell reference, range, sheet-qualified reference, or function call
            if (char.IsLetter(c) || c == '$' || c == '\'')
            {
                parts.Add(ScanIdentifier(formula, ref i, worksheet));
                continue;
            }

            // Two-character operators: <>, <=, >=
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

            // Single-character operators and punctuation
            if ("+-*/^&=<>(),".IndexOf(c) >= 0)
            {
                parts.Add(new ExcelFormulaOperatorPart(c.ToString()));
                i++;
                continue;
            }

            // Unknown character — skip
            i++;
        }

        return parts.AsReadOnly();
    }

    // Scans a numeric literal (integer, decimal, scientific notation).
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

    // Scans a cell reference, range, sheet-qualified reference, or function call.
    private static ExcelFormulaPartBase ScanIdentifier(string formula, ref int i, ExcelWorksheet worksheet)
    {
        int start = i;

        // Handle single-quoted sheet names: 'My Sheet'!A1
        if (formula[i] == '\'')
        {
            i++; // opening '
            while (i < formula.Length && formula[i] != '\'') i++;
            if (i < formula.Length) i++; // closing '
            if (i < formula.Length && formula[i] == '!') i++;
        }

        // Consume letters, digits, $ (absolute refs), ! (sheet separator), : (ranges)
        while (i < formula.Length && (char.IsLetterOrDigit(formula[i]) || formula[i] == '$' || formula[i] == '!' || formula[i] == ':'))
            i++;

        string identifier = formula[start..i];

        // A following '(' means this is a function call — scan to matching ')'
        if (i < formula.Length && formula[i] == '(')
        {
            int argsStart = i + 1;
            int depth = 0;

            while (i < formula.Length)
            {
                char ch = formula[i];

                if (ch == '"') // skip over string literals inside args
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

        return identifier.Contains(':', StringComparison.Ordinal)
            ? new ExcelCellRangeReferencePart(identifier)
            : new ExcelCellReferencePart(identifier);
    }

    internal bool _formulaChanged = false;
    private string? _text;
    private readonly ExcelCell _cell;
    private IReadOnlyList<ExcelFormulaPartBase>? _partsCache;
    private List<ExcelCell> _cellDependencies = new List<ExcelCell>();
}