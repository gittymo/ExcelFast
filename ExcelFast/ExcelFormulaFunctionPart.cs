namespace ExcelFast;

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

/// <summary>
/// A worksheet function call in a formula, e.g. <c>SUM(A1:A10)</c> or
/// <c>IF(A1&gt;0,"Yes","No")</c>.
/// <see cref="Value"/> returns the evaluated result as a string and
/// <see cref="Text"/> returns the original function call text.
/// </summary>
public sealed class ExcelFormulaFunctionPart : ExcelFormulaPartBase, ICompositeExcelFormulaPart
{
    private readonly ExcelWorksheet _worksheet;
    private IReadOnlyList<ExcelFormulaPartBase>? _argumentsCache;

    public ExcelFormulaFunctionPart(string functionName, string rawArguments, ExcelWorksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(functionName);
        ArgumentNullException.ThrowIfNull(rawArguments);
        ArgumentNullException.ThrowIfNull(worksheet);

        FunctionName = functionName.Trim();
        RawArguments = rawArguments;
        _worksheet = worksheet;
    }

    /// <summary>The function name, e.g. <c>"SUM"</c> or <c>"IF"</c>.</summary>
    public string FunctionName { get; }

    /// <summary>
    /// The raw, unparsed argument list as it appears between the parentheses,
    /// e.g. <c>"A1:A10, 2"</c>.
    /// </summary>
    public string RawArguments { get; }

    public IReadOnlyList<ExcelFormulaPartBase> Arguments => _argumentsCache ??= ParseArguments(RawArguments, _worksheet);

    IReadOnlyList<ExcelFormulaPartBase> ICompositeExcelFormulaPart.Parts => Arguments;

    /// <inheritdoc/>
    public override string Value => EvaluateFunction(FunctionName, Arguments);

    public override string Text => $"{FunctionName}({RawArguments})";

    private static readonly Dictionary<string, Func<IReadOnlyList<ExcelFormulaPartBase>, string>> FunctionHandlers = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AND"] = And,
        ["AVERAGE"] = Average,
        ["COUNT"] = Count,
        ["COUNTIFS"] = CountIfs,
        ["EOMONTH"] = EoMonth,
        ["FIND"] = Find,
        ["IF"] = If,
        ["IFERROR"] = IfError,
        ["INFO"] = Info,
        ["ISNA"] = IsNa,
        ["LEN"] = Len,
        ["MAX"] = Max,
        ["MAXIFS"] = MaxIfs,
        ["MID"] = Mid,
        ["MIN"] = Min,
        ["OR"] = Or,
        ["ROUND"] = Round,
        ["ROUNDDOWN"] = RoundDown,
        ["ROUNDUP"] = RoundUp,
        ["SUM"] = Sum,
        ["SUMIF"] = SumIf,
        ["TODAY"] = Today,
        ["UPPER"] = Upper,
        ["VLOOKUP"] = VLookup
    };

    private static string EvaluateFunction(string functionName, IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (!FunctionHandlers.TryGetValue(functionName, out var handler))
        {
            return "#NAME?";
        }

        try
        {
            return handler(arguments);
        }
        catch (ArgumentException)
        {
            return "#VALUE!";
        }
        catch (DivideByZeroException)
        {
            return "#DIV/0!";
        }
        catch
        {
            return "#VALUE!";
        }
    }

    internal static string EvaluateFormulaParts(IReadOnlyList<ExcelFormulaPartBase> parts)
    {
        try
        {
            return FormatResult(EvaluateExpression(parts));
        }
        catch (DivideByZeroException)
        {
            return "#DIV/0!";
        }
        catch
        {
            return "#VALUE!";
        }
    }

    private static IReadOnlyList<ExcelFormulaPartBase> ParseArguments(string rawArguments, ExcelWorksheet worksheet)
    {
        if (string.IsNullOrWhiteSpace(rawArguments))
        {
            return Array.Empty<ExcelFormulaPartBase>();
        }

        List<ExcelFormulaPartBase> arguments = new();

        foreach (string rawArgument in SplitArguments(rawArguments))
        {
            string trimmedArgument = rawArgument.Trim();
            if (trimmedArgument.Length == 0)
            {
                arguments.Add(new ExcelFormulaStringConstantPart(string.Empty));
                continue;
            }

            IReadOnlyList<ExcelFormulaPartBase> parts = ExcelFormula.ParseParts(trimmedArgument, worksheet)
                .Where(part => part is not ExcelFormulaOperatorPart { Value: "," })
                .ToList()
                .AsReadOnly();

            if (parts.Count == 0)
            {
                arguments.Add(new ExcelFormulaStringConstantPart(string.Empty));
            }
            else if (parts.Count == 1)
            {
                arguments.Add(parts[0]);
            }
            else
            {
                arguments.Add(new ExcelFormulaExpressionPart(trimmedArgument, parts));
            }
        }

        return arguments.AsReadOnly();
    }

    private static IEnumerable<string> SplitArguments(string rawArguments)
    {
        var current = new StringBuilder();
        int depth = 0;
        bool insideString = false;

        for (int i = 0; i < rawArguments.Length; i++)
        {
            char ch = rawArguments[i];

            if (ch == '"')
            {
                current.Append(ch);

                if (insideString && i + 1 < rawArguments.Length && rawArguments[i + 1] == '"')
                {
                    current.Append(rawArguments[++i]);
                    continue;
                }

                insideString = !insideString;
                continue;
            }

            if (!insideString)
            {
                if (ch == '(')
                {
                    depth++;
                }
                else if (ch == ')')
                {
                    depth--;
                }
                else if (ch == ',' && depth == 0)
                {
                    yield return current.ToString();
                    current.Clear();
                    continue;
                }
            }

            current.Append(ch);
        }

        yield return current.ToString();
    }

    private static string And(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count == 0)
        {
            return "#VALUE!";
        }

        foreach (ExcelFormulaPartBase argument in arguments)
        {
            foreach (object? value in EnumerateValues(argument))
            {
                if (TryGetError(value, out string? error))
                {
                    return error;
                }

                if (IsBlank(value))
                {
                    continue;
                }

                if (!TryConvertToBoolean(value, out bool booleanValue))
                {
                    return "#VALUE!";
                }

                if (!booleanValue)
                {
                    return "FALSE";
                }
            }
        }

        return "TRUE";
    }

    private static string Average(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        double total = 0d;
        int count = 0;

        foreach (object? value in EnumerateArgumentValues(arguments))
        {
            if (TryGetError(value, out string? error))
            {
                return error;
            }

            if (TryConvertToDouble(value, out double number))
            {
                total += number;
                count++;
            }
        }

        return count == 0 ? "#DIV/0!" : FormatResult(total / count);
    }

    private static string Count(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        int count = 0;

        foreach (object? value in EnumerateArgumentValues(arguments))
        {
            if (TryGetError(value, out string? error))
            {
                return error;
            }

            if (TryConvertToDouble(value, out _))
            {
                count++;
            }
        }

        return count.ToString(CultureInfo.InvariantCulture);
    }

    private static string CountIfs(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count < 2 || arguments.Count % 2 != 0)
        {
            return "#VALUE!";
        }

        List<(ExcelCellRangeReference Range, ExcelFormulaPartBase Criteria)> criteriaPairs = new();
        for (int i = 0; i < arguments.Count; i += 2)
        {
            if (!TryGetRange(arguments[i], out ExcelCellRangeReference? range))
            {
                return "#VALUE!";
            }

            criteriaPairs.Add((range, arguments[i + 1]));
        }

        ExcelCellRangeReference firstRange = criteriaPairs[0].Range;
        foreach ((ExcelCellRangeReference range, _) in criteriaPairs.Skip(1))
        {
            if (!HaveSameShape(firstRange, range))
            {
                return "#VALUE!";
            }
        }

        int matchCount = 0;
        for (int rowOffset = 0; rowOffset < GetRowCount(firstRange); rowOffset++)
        {
            for (int columnOffset = 0; columnOffset < GetColumnCount(firstRange); columnOffset++)
            {
                bool allMatched = true;
                foreach ((ExcelCellRangeReference range, ExcelFormulaPartBase criteria) in criteriaPairs)
                {
                    if (!TryMatchesCriteria(GetCell(range, rowOffset, columnOffset), criteria, out bool matched, out string? error))
                    {
                        return error ?? "#VALUE!";
                    }

                    if (!matched)
                    {
                        allMatched = false;
                        break;
                    }
                }

                if (allMatched)
                {
                    matchCount++;
                }
            }
        }

        return matchCount.ToString(CultureInfo.InvariantCulture);
    }

    private static string EoMonth(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count != 2)
        {
            return "#VALUE!";
        }

        if (!TryGetDate(arguments[0], out DateTime startDate, out string? error))
        {
            return error ?? "#VALUE!";
        }

        if (!TryGetInteger(arguments[1], out int months, out error))
        {
            return error ?? "#VALUE!";
        }

        DateTime endOfMonth = new DateTime(startDate.Year, startDate.Month, 1)
            .AddMonths(months + 1)
            .AddDays(-1);

        return FormatResult(endOfMonth);
    }

    private static string Find(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count < 2 || arguments.Count > 3)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? findTextValue, out string? error))
        {
            return error ?? "#VALUE!";
        }

        if (!TryResolveValue(arguments[1], out object? withinTextValue, out error))
        {
            return error ?? "#VALUE!";
        }

        if (TryGetError(findTextValue, out error) || TryGetError(withinTextValue, out error))
        {
            return error;
        }

        int startIndex = 1;
        if (arguments.Count == 3 && !TryGetInteger(arguments[2], out startIndex, out error))
        {
            return error ?? "#VALUE!";
        }

        string findText = GetText(findTextValue);
        string withinText = GetText(withinTextValue);

        if (startIndex < 1 || startIndex > withinText.Length + 1)
        {
            return "#VALUE!";
        }

        int matchIndex = withinText.IndexOf(findText, startIndex - 1, StringComparison.Ordinal);
        return matchIndex >= 0
            ? (matchIndex + 1).ToString(CultureInfo.InvariantCulture)
            : "#VALUE!";
    }

    private static string If(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count < 2 || arguments.Count > 3)
        {
            return "#VALUE!";
        }

        if (!TryGetBoolean(arguments[0], out bool condition, out string? error))
        {
            return error ?? "#VALUE!";
        }

        ExcelFormulaPartBase branch = condition
            ? arguments[1]
            : arguments.Count >= 3 ? arguments[2] : new ExcelFormulaStringConstantPart("FALSE");

        if (!TryResolveValue(branch, out object? branchValue, out error))
        {
            return error ?? "#VALUE!";
        }

        return TryGetError(branchValue, out error) ? error : FormatResult(branchValue);
    }

    private static string IfError(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count != 2)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? result, out string? error) || TryGetError(result, out error))
        {
            if (!TryResolveValue(arguments[1], out object? fallback, out error))
            {
                return error ?? "#VALUE!";
            }

            return TryGetError(fallback, out error) ? error : FormatResult(fallback);
        }

        return FormatResult(result);
    }

    private static string Info(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count != 1)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? typeValue, out string? error))
        {
            return error ?? "#VALUE!";
        }

        if (TryGetError(typeValue, out error))
        {
            return error;
        }

        return GetText(typeValue).Trim().ToLowerInvariant() switch
        {
            "directory" => Environment.CurrentDirectory,
            "numfile" => "1",
            "origin" => "$A:$IV",
            "osversion" => Environment.OSVersion.VersionString,
            "recalc" => "Automatic",
            "release" => Environment.Version.ToString(),
            "system" => OperatingSystem.IsWindows() ? "pcdos" : OperatingSystem.IsMacOS() ? "mac" : "unix",
            _ => "#N/A"
        };
    }

    private static string IsNa(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count != 1)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? value, out string? error))
        {
            return string.Equals(error, "#N/A", StringComparison.OrdinalIgnoreCase) ? "TRUE" : "FALSE";
        }

        return value is string text && string.Equals(text, "#N/A", StringComparison.OrdinalIgnoreCase)
            ? "TRUE"
            : "FALSE";
    }

    private static string Len(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count != 1)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? value, out string? error))
        {
            return error ?? "#VALUE!";
        }

        return TryGetError(value, out error)
            ? error
            : GetText(value).Length.ToString(CultureInfo.InvariantCulture);
    }

    private static string Max(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        double? maximum = null;

        foreach (object? value in EnumerateArgumentValues(arguments))
        {
            if (TryGetError(value, out string? error))
            {
                return error;
            }

            if (TryConvertToDouble(value, out double number))
            {
                maximum = maximum.HasValue ? Math.Max(maximum.Value, number) : number;
            }
        }

        return FormatResult(maximum ?? 0d);
    }

    private static string MaxIfs(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count < 3 || arguments.Count % 2 == 0)
        {
            return "#VALUE!";
        }

        if (!TryGetRange(arguments[0], out ExcelCellRangeReference? maxRange))
        {
            return "#VALUE!";
        }

        List<(ExcelCellRangeReference Range, ExcelFormulaPartBase Criteria)> criteriaPairs = new();
        for (int i = 1; i < arguments.Count; i += 2)
        {
            if (!TryGetRange(arguments[i], out ExcelCellRangeReference? range))
            {
                return "#VALUE!";
            }

            if (!HaveSameShape(maxRange, range))
            {
                return "#VALUE!";
            }

            criteriaPairs.Add((range, arguments[i + 1]));
        }

        double? maximum = null;
        for (int rowOffset = 0; rowOffset < GetRowCount(maxRange); rowOffset++)
        {
            for (int columnOffset = 0; columnOffset < GetColumnCount(maxRange); columnOffset++)
            {
                bool allMatched = true;
                foreach ((ExcelCellRangeReference range, ExcelFormulaPartBase criteria) in criteriaPairs)
                {
                    if (!TryMatchesCriteria(GetCell(range, rowOffset, columnOffset), criteria, out bool matched, out string? error))
                    {
                        return error ?? "#VALUE!";
                    }

                    if (!matched)
                    {
                        allMatched = false;
                        break;
                    }
                }

                if (!allMatched)
                {
                    continue;
                }

                object? candidateValue = GetCell(maxRange, rowOffset, columnOffset).Value;
                if (TryGetError(candidateValue, out string? candidateError))
                {
                    return candidateError;
                }

                if (TryConvertToDouble(candidateValue, out double candidateNumber))
                {
                    maximum = maximum.HasValue ? Math.Max(maximum.Value, candidateNumber) : candidateNumber;
                }
            }
        }

        return FormatResult(maximum ?? 0d);
    }

    private static string Mid(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count != 3)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? textValue, out string? error))
        {
            return error ?? "#VALUE!";
        }

        if (TryGetError(textValue, out error))
        {
            return error;
        }

        if (!TryGetInteger(arguments[1], out int startIndex, out error) || !TryGetInteger(arguments[2], out int length, out error))
        {
            return error ?? "#VALUE!";
        }

        if (startIndex < 1 || length < 0)
        {
            return "#VALUE!";
        }

        string text = GetText(textValue);
        if (startIndex > text.Length)
        {
            return string.Empty;
        }

        int zeroBasedStart = startIndex - 1;
        int safeLength = Math.Min(length, text.Length - zeroBasedStart);
        return text.Substring(zeroBasedStart, safeLength);
    }

    private static string Min(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        double? minimum = null;

        foreach (object? value in EnumerateArgumentValues(arguments))
        {
            if (TryGetError(value, out string? error))
            {
                return error;
            }

            if (TryConvertToDouble(value, out double number))
            {
                minimum = minimum.HasValue ? Math.Min(minimum.Value, number) : number;
            }
        }

        return FormatResult(minimum ?? 0d);
    }

    private static string Or(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count == 0)
        {
            return "#VALUE!";
        }

        foreach (ExcelFormulaPartBase argument in arguments)
        {
            foreach (object? value in EnumerateValues(argument))
            {
                if (TryGetError(value, out string? error))
                {
                    return error;
                }

                if (IsBlank(value))
                {
                    continue;
                }

                if (!TryConvertToBoolean(value, out bool booleanValue))
                {
                    return "#VALUE!";
                }

                if (booleanValue)
                {
                    return "TRUE";
                }
            }
        }

        return "FALSE";
    }

    private static string Round(IReadOnlyList<ExcelFormulaPartBase> arguments) => ApplyRounding(arguments, RoundMode.Standard);

    private static string RoundDown(IReadOnlyList<ExcelFormulaPartBase> arguments) => ApplyRounding(arguments, RoundMode.Down);

    private static string RoundUp(IReadOnlyList<ExcelFormulaPartBase> arguments) => ApplyRounding(arguments, RoundMode.Up);

    private static string Sum(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        double total = 0d;

        foreach (object? value in EnumerateArgumentValues(arguments))
        {
            if (TryGetError(value, out string? error))
            {
                return error;
            }

            if (TryConvertToDouble(value, out double number))
            {
                total += number;
            }
        }

        return FormatResult(total);
    }

    private static string SumIf(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count < 2 || arguments.Count > 3)
        {
            return "#VALUE!";
        }

        if (!TryGetRange(arguments[0], out ExcelCellRangeReference? criteriaRange))
        {
            return "#VALUE!";
        }

        ExcelCellRangeReference sumRange = criteriaRange;
        if (arguments.Count == 3)
        {
            if (!TryGetRange(arguments[2], out ExcelCellRangeReference? parsedSumRange) || !HaveSameShape(criteriaRange, parsedSumRange))
            {
                return "#VALUE!";
            }

            sumRange = parsedSumRange;
        }

        double total = 0d;
        for (int rowOffset = 0; rowOffset < GetRowCount(criteriaRange); rowOffset++)
        {
            for (int columnOffset = 0; columnOffset < GetColumnCount(criteriaRange); columnOffset++)
            {
                ExcelCell criteriaCell = GetCell(criteriaRange, rowOffset, columnOffset);
                if (!TryMatchesCriteria(criteriaCell, arguments[1], out bool matched, out string? error))
                {
                    return error ?? "#VALUE!";
                }

                if (!matched)
                {
                    continue;
                }

                object? sumValue = GetCell(sumRange, rowOffset, columnOffset).Value;
                if (TryGetError(sumValue, out error))
                {
                    return error;
                }

                if (TryConvertToDouble(sumValue, out double number))
                {
                    total += number;
                }
            }
        }

        return FormatResult(total);
    }

    private static string Today(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        return arguments.Count == 0
            ? DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : "#VALUE!";
    }

    private static string Upper(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count != 1)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? value, out string? error))
        {
            return error ?? "#VALUE!";
        }

        return TryGetError(value, out error)
            ? error
            : GetText(value).ToUpperInvariant();
    }

    private static string VLookup(IReadOnlyList<ExcelFormulaPartBase> arguments)
    {
        if (arguments.Count < 3 || arguments.Count > 4)
        {
            return "#VALUE!";
        }

        if (!TryResolveValue(arguments[0], out object? lookupValue, out string? error))
        {
            return error ?? "#VALUE!";
        }

        if (TryGetError(lookupValue, out error))
        {
            return error;
        }

        if (!TryGetRange(arguments[1], out ExcelCellRangeReference? tableArray))
        {
            return "#VALUE!";
        }

        if (!TryGetInteger(arguments[2], out int columnIndex, out error))
        {
            return error ?? "#VALUE!";
        }

        if (columnIndex < 1)
        {
            return "#VALUE!";
        }

        if (columnIndex > GetColumnCount(tableArray))
        {
            return "#REF!";
        }

        bool approximateMatch = true;
        if (arguments.Count == 4 && !TryGetBoolean(arguments[3], out approximateMatch, out error))
        {
            return error ?? "#VALUE!";
        }

        ExcelCell? approximateResultCell = null;
        for (int rowOffset = 0; rowOffset < GetRowCount(tableArray); rowOffset++)
        {
            ExcelCell lookupCell = GetCell(tableArray, rowOffset, 0);
            object? candidateValue = lookupCell.Value;

            if (TryGetError(candidateValue, out error))
            {
                return error;
            }

            if (CompareValues(candidateValue, lookupValue, out int comparison) && comparison == 0)
            {
                object? exactValue = GetCell(tableArray, rowOffset, columnIndex - 1).Value;
                return TryGetError(exactValue, out error) ? error : FormatResult(exactValue);
            }

            if (approximateMatch && CompareValues(candidateValue, lookupValue, out comparison) && comparison <= 0)
            {
                approximateResultCell = GetCell(tableArray, rowOffset, columnIndex - 1);
            }
        }

        if (approximateMatch && approximateResultCell is not null)
        {
            object? approximateValue = approximateResultCell.Value;
            return TryGetError(approximateValue, out error) ? error : FormatResult(approximateValue);
        }

        return "#N/A";
    }

    private enum RoundMode
    {
        Standard,
        Down,
        Up
    }

    private static string ApplyRounding(IReadOnlyList<ExcelFormulaPartBase> arguments, RoundMode mode)
    {
        if (arguments.Count != 2)
        {
            return "#VALUE!";
        }

        if (!TryGetNumber(arguments[0], out double number, out string? error))
        {
            return error ?? "#VALUE!";
        }

        if (!TryGetInteger(arguments[1], out int digits, out error))
        {
            return error ?? "#VALUE!";
        }

        double factor = Math.Pow(10d, digits);
        double rounded = mode switch
        {
            RoundMode.Standard => Math.Round(number, digits, MidpointRounding.AwayFromZero),
            RoundMode.Down => number >= 0d ? Math.Floor(number * factor) / factor : Math.Ceiling(number * factor) / factor,
            RoundMode.Up => number >= 0d ? Math.Ceiling(number * factor) / factor : Math.Floor(number * factor) / factor,
            _ => number
        };

        return FormatResult(rounded);
    }

    private static IEnumerable<object?> EnumerateArgumentValues(IEnumerable<ExcelFormulaPartBase> arguments)
    {
        foreach (ExcelFormulaPartBase argument in arguments)
        {
            foreach (object? value in EnumerateValues(argument))
            {
                yield return value;
            }
        }
    }

    private static IEnumerable<object?> EnumerateValues(ExcelFormulaPartBase argument)
    {
        if (TryGetRange(argument, out ExcelCellRangeReference? range))
        {
            foreach (ExcelCell cell in EnumerateCells(range))
            {
                yield return cell.Value;
            }

            yield break;
        }

        if (TryResolveValue(argument, out object? value, out string? error))
        {
            yield return value;
            yield break;
        }

        yield return error ?? "#VALUE!";
    }

    private static bool TryGetRange(ExcelFormulaPartBase argument, [NotNullWhen(true)] out ExcelCellRangeReference? range)
    {
        switch (argument)
        {
            case ExcelCellRangeReferencePart { Value: not null } rangePart:
                range = rangePart.Value;
                return true;
            case ExcelCellReferencePart { CellReference: not null } cellReferencePart:
                range = new ExcelCellRangeReference(cellReferencePart.CellReference.Cell, cellReferencePart.CellReference.Cell);
                return true;
            default:
                range = ResolveValue(argument) as ExcelCellRangeReference;
                return range != null;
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

    private static int GetRowCount(ExcelCellRangeReference range) => range.EndReference.RowIndex - range.StartReference.RowIndex + 1;

    private static int GetColumnCount(ExcelCellRangeReference range) => range.EndReference.ColumnIndex - range.StartReference.ColumnIndex + 1;

    private static bool HaveSameShape(ExcelCellRangeReference left, ExcelCellRangeReference right)
    {
        return GetRowCount(left) == GetRowCount(right) && GetColumnCount(left) == GetColumnCount(right);
    }

    private static ExcelCell GetCell(ExcelCellRangeReference range, int rowOffset, int columnOffset)
    {
        ExcelWorksheet worksheet = range.StartReference.Cell.Worksheet;
        return worksheet.GetOrCreateCell(range.StartReference.ColumnIndex + columnOffset, range.StartReference.RowIndex + rowOffset);
    }

    private static bool TryResolveValue(ExcelFormulaPartBase argument, out object? value, out string? error)
    {
        try
        {
            value = ResolveValue(argument);
            error = null;
            return true;
        }
        catch
        {
            value = null;
            error = "#VALUE!";
            return false;
        }
    }

    private static object? ResolveValue(ExcelFormulaPartBase argument)
    {
        return argument switch
        {
            ExcelFormulaExpressionPart expressionPart => expressionPart.ObjectValue,
            _ => argument.Value
        };
    }

    private static bool TryGetNumber(ExcelFormulaPartBase argument, out double number, out string? error)
    {
        if (!TryResolveValue(argument, out object? value, out error))
        {
            number = 0d;
            return false;
        }

        if (TryGetError(value, out error))
        {
            number = 0d;
            return false;
        }

        if (!TryConvertToDouble(value, out number))
        {
            error = "#VALUE!";
            return false;
        }

        error = null;
        return true;
    }

    private static bool TryGetInteger(ExcelFormulaPartBase argument, out int number, out string? error)
    {
        if (!TryGetNumber(argument, out double numericValue, out error))
        {
            number = 0;
            return false;
        }

        number = (int)Math.Truncate(numericValue);
        error = null;
        return true;
    }

    private static bool TryGetBoolean(ExcelFormulaPartBase argument, out bool value, out string? error)
    {
        if (!TryResolveValue(argument, out object? resolvedValue, out error))
        {
            value = false;
            return false;
        }

        if (TryGetError(resolvedValue, out error))
        {
            value = false;
            return false;
        }

        if (!TryConvertToBoolean(resolvedValue, out value))
        {
            error = "#VALUE!";
            return false;
        }

        error = null;
        return true;
    }

    private static bool TryGetDate(ExcelFormulaPartBase argument, out DateTime value, out string? error)
    {
        if (!TryResolveValue(argument, out object? resolvedValue, out error))
        {
            value = default;
            return false;
        }

        if (TryGetError(resolvedValue, out error))
        {
            value = default;
            return false;
        }

        if (!TryConvertToDate(resolvedValue, out value))
        {
            error = "#VALUE!";
            return false;
        }

        error = null;
        return true;
    }

    private static bool TryConvertToDouble(object? value, out double number)
    {
        switch (value)
        {
            case null:
                number = 0d;
                return false;
            case double doubleValue:
                number = doubleValue;
                return true;
            case float floatValue:
                number = floatValue;
                return true;
            case decimal decimalValue:
                number = (double)decimalValue;
                return true;
            case int intValue:
                number = intValue;
                return true;
            case long longValue:
                number = longValue;
                return true;
            case bool boolValue:
                number = boolValue ? 1d : 0d;
                return true;
            case DateTime dateTimeValue:
                number = dateTimeValue.ToOADate();
                return true;
            case string text:
                text = text.Trim();
                if (text.Length == 0 || TryGetError(text, out _))
                {
                    number = 0d;
                    return false;
                }

                if (string.Equals(text, "TRUE", StringComparison.OrdinalIgnoreCase))
                {
                    number = 1d;
                    return true;
                }

                if (string.Equals(text, "FALSE", StringComparison.OrdinalIgnoreCase))
                {
                    number = 0d;
                    return true;
                }

                return double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out number);
            default:
                if (value is IConvertible convertible)
                {
                    try
                    {
                        number = convertible.ToDouble(CultureInfo.InvariantCulture);
                        return true;
                    }
                    catch
                    {
                    }
                }

                number = 0d;
                return false;
        }
    }

    private static bool TryConvertToBoolean(object? value, out bool result)
    {
        switch (value)
        {
            case bool boolValue:
                result = boolValue;
                return true;
            case string text:
                text = text.Trim();
                if (text.Length == 0 || TryGetError(text, out _))
                {
                    result = false;
                    return false;
                }

                if (string.Equals(text, "TRUE", StringComparison.OrdinalIgnoreCase))
                {
                    result = true;
                    return true;
                }

                if (string.Equals(text, "FALSE", StringComparison.OrdinalIgnoreCase))
                {
                    result = false;
                    return true;
                }

                if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericText))
                {
                    result = numericText != 0d;
                    return true;
                }

                result = false;
                return false;
            default:
                if (TryConvertToDouble(value, out double numericValue))
                {
                    result = numericValue != 0d;
                    return true;
                }

                result = false;
                return false;
        }
    }

    private static bool TryConvertToDate(object? value, out DateTime result)
    {
        switch (value)
        {
            case DateTime dateTimeValue:
                result = dateTimeValue;
                return true;
            case string text:
                text = text.Trim();
                if (text.Length == 0 || TryGetError(text, out _))
                {
                    result = default;
                    return false;
                }

                if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double serialDate))
                {
                    try
                    {
                        result = DateTime.FromOADate(serialDate);
                        return true;
                    }
                    catch
                    {
                        result = default;
                        return false;
                    }
                }

                return DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out result)
                    || DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out result);
            default:
                if (TryConvertToDouble(value, out double numericValue))
                {
                    try
                    {
                        result = DateTime.FromOADate(numericValue);
                        return true;
                    }
                    catch
                    {
                        result = default;
                        return false;
                    }
                }

                result = default;
                return false;
        }
    }

    private static bool TryGetError(object? value, [NotNullWhen(true)] out string? error)
    {
        if (value is string text && text.TrimStart().StartsWith('#'))
        {
            error = text;
            return true;
        }

        error = null;
        return false;
    }

    private static bool IsBlank(object? value)
    {
        return value is null || value is string text && string.IsNullOrWhiteSpace(text);
    }

    private static string GetText(object? value)
    {
        return value switch
        {
            null => string.Empty,
            string text => text,
            bool booleanValue => booleanValue ? "TRUE" : "FALSE",
            DateTime dateTimeValue => dateTimeValue.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture) ?? string.Empty,
            _ => value.ToString() ?? string.Empty
        };
    }

    private static string FormatResult(object? value) => GetText(value);

    private static bool CompareValues(object? left, object? right, out int comparison)
    {
        if (TryConvertToDouble(left, out double leftNumeric) && TryConvertToDouble(right, out double rightNumeric))
        {
            comparison = leftNumeric.CompareTo(rightNumeric);
            return true;
        }

        comparison = string.Compare(GetText(left), GetText(right), StringComparison.OrdinalIgnoreCase);
        return true;
    }

    private static bool TryMatchesCriteria(ExcelCell? cell, ExcelFormulaPartBase criteriaPart, out bool matched, out string? error)
    {
        matched = false;

        if (!TryResolveValue(criteriaPart, out object? criteriaValue, out error))
        {
            return false;
        }

        if (TryGetError(criteriaValue, out error))
        {
            return false;
        }

        string criterionText = GetText(criteriaValue).Trim();
        string cellText = cell?.Value ?? string.Empty;

        if (TryGetError(cellText, out error))
        {
            return false;
        }

        string operation = "=";
        foreach (string candidate in new[] { ">=", "<=", "<>", ">", "<", "=" })
        {
            if (criterionText.StartsWith(candidate, StringComparison.Ordinal))
            {
                operation = candidate;
                criterionText = criterionText[candidate.Length..];
                break;
            }
        }

        criterionText = criterionText.Trim();

        if ((criterionText.Contains('*') || criterionText.Contains('?')) && (operation == "=" || operation == "<>"))
        {
            string regexPattern = "^" + Regex.Escape(criterionText)
                .Replace(@"\*", ".*")
                .Replace(@"\?", ".") + "$";

            bool wildcardMatched = Regex.IsMatch(cellText, regexPattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            matched = operation == "=" ? wildcardMatched : !wildcardMatched;
            error = null;
            return true;
        }

        if (TryConvertToDouble(cellText, out double cellNumeric) && TryConvertToDouble(criterionText, out double criteriaNumeric))
        {
            matched = operation switch
            {
                "=" => cellNumeric == criteriaNumeric,
                "<>" => cellNumeric != criteriaNumeric,
                ">" => cellNumeric > criteriaNumeric,
                ">=" => cellNumeric >= criteriaNumeric,
                "<" => cellNumeric < criteriaNumeric,
                "<=" => cellNumeric <= criteriaNumeric,
                _ => false
            };

            error = null;
            return true;
        }

        if (TryConvertToDate(cellText, out DateTime cellDate) && TryConvertToDate(criterionText, out DateTime criteriaDate))
        {
            int comparison = cellDate.CompareTo(criteriaDate);
            matched = operation switch
            {
                "=" => comparison == 0,
                "<>" => comparison != 0,
                ">" => comparison > 0,
                ">=" => comparison >= 0,
                "<" => comparison < 0,
                "<=" => comparison <= 0,
                _ => false
            };

            error = null;
            return true;
        }

        int textComparison = string.Compare(cellText, criterionText, StringComparison.OrdinalIgnoreCase);
        matched = operation switch
        {
            "=" => textComparison == 0,
            "<>" => textComparison != 0,
            ">" => textComparison > 0,
            ">=" => textComparison >= 0,
            "<" => textComparison < 0,
            "<=" => textComparison <= 0,
            _ => false
        };

        error = null;
        return true;
    }

    private static object? EvaluateExpression(IReadOnlyList<ExcelFormulaPartBase> parts)
    {
        if (parts.Count == 0)
        {
            return string.Empty;
        }

        if (parts.Count == 1)
        {
            return ResolveValue(parts[0]);
        }

        Stack<object?> values = new();
        Stack<string> operators = new();
        bool expectOperand = true;

        foreach (ExcelFormulaPartBase part in parts)
        {
            if (part is not ExcelFormulaOperatorPart operatorPart)
            {
                values.Push(ResolveValue(part));
                expectOperand = false;
                continue;
            }

            string operatorText = operatorPart.Value;
            if (operatorText == "(")
            {
                operators.Push(operatorText);
                expectOperand = true;
                continue;
            }

            if (operatorText == ")")
            {
                while (operators.Count > 0 && operators.Peek() != "(")
                {
                    ApplyTopOperator(values, operators);
                }

                if (operators.Count > 0 && operators.Peek() == "(")
                {
                    operators.Pop();
                }

                expectOperand = false;
                continue;
            }

            if (expectOperand && (operatorText == "+" || operatorText == "-"))
            {
                values.Push(0d);
            }

            while (operators.Count > 0 && ShouldApplyOperatorBefore(operators.Peek(), operatorText))
            {
                ApplyTopOperator(values, operators);
            }

            operators.Push(operatorText);
            expectOperand = true;
        }

        while (operators.Count > 0)
        {
            ApplyTopOperator(values, operators);
        }

        return values.Count > 0 ? values.Pop() : string.Empty;
    }

    private static void ApplyTopOperator(Stack<object?> values, Stack<string> operators)
    {
        string operatorText = operators.Pop();
        if (operatorText == "(")
        {
            return;
        }

        object? right = values.Count > 0 ? values.Pop() : null;
        object? left = values.Count > 0 ? values.Pop() : null;
        values.Push(ApplyOperator(left, right, operatorText));
    }

    private static bool ShouldApplyOperatorBefore(string stackedOperator, string incomingOperator)
    {
        if (stackedOperator == "(")
        {
            return false;
        }

        int stackedPrecedence = GetOperatorPrecedence(stackedOperator);
        int incomingPrecedence = GetOperatorPrecedence(incomingOperator);

        return stackedPrecedence > incomingPrecedence
            || (stackedPrecedence == incomingPrecedence && incomingOperator != "^");
    }

    private static int GetOperatorPrecedence(string operatorText)
    {
        return operatorText switch
        {
            "=" or "<>" or "<" or "<=" or ">" or ">=" => 1,
            "&" => 2,
            "+" or "-" => 3,
            "*" or "/" => 4,
            "^" => 5,
            _ => 0
        };
    }

    private static object? ApplyOperator(object? left, object? right, string operatorText)
    {
        if (TryGetError(left, out string? leftError))
        {
            return leftError;
        }

        if (TryGetError(right, out string? rightError))
        {
            return rightError;
        }

        return operatorText switch
        {
            "&" => GetText(left) + GetText(right),
            "+" => TryConvertToDouble(left, out double addLeft) && TryConvertToDouble(right, out double addRight) ? addLeft + addRight : "#VALUE!",
            "-" => TryConvertToDouble(left, out double subtractLeft) && TryConvertToDouble(right, out double subtractRight) ? subtractLeft - subtractRight : "#VALUE!",
            "*" => TryConvertToDouble(left, out double multiplyLeft) && TryConvertToDouble(right, out double multiplyRight) ? multiplyLeft * multiplyRight : "#VALUE!",
            "/" => TryConvertToDouble(left, out double divideLeft) && TryConvertToDouble(right, out double divideRight)
                ? divideRight == 0d ? "#DIV/0!" : divideLeft / divideRight
                : "#VALUE!",
            "^" => TryConvertToDouble(left, out double powerLeft) && TryConvertToDouble(right, out double powerRight) ? Math.Pow(powerLeft, powerRight) : "#VALUE!",
            "=" => CompareValues(left, right, out int equalsComparison) ? equalsComparison == 0 : "#VALUE!",
            "<>" => CompareValues(left, right, out int notEqualsComparison) ? notEqualsComparison != 0 : "#VALUE!",
            "<" => CompareValues(left, right, out int lessThanComparison) ? lessThanComparison < 0 : "#VALUE!",
            "<=" => CompareValues(left, right, out int lessThanOrEqualComparison) ? lessThanOrEqualComparison <= 0 : "#VALUE!",
            ">" => CompareValues(left, right, out int greaterThanComparison) ? greaterThanComparison > 0 : "#VALUE!",
            ">=" => CompareValues(left, right, out int greaterThanOrEqualComparison) ? greaterThanOrEqualComparison >= 0 : "#VALUE!",
            _ => "#VALUE!"
        };
    }

    private sealed class ExcelFormulaExpressionPart : ExcelFormulaPartBase, ICompositeExcelFormulaPart
    {
        private readonly IReadOnlyList<ExcelFormulaPartBase> _parts;

        public ExcelFormulaExpressionPart(string text, IReadOnlyList<ExcelFormulaPartBase> parts)
        {
            ArgumentNullException.ThrowIfNull(text);
            ArgumentNullException.ThrowIfNull(parts);

            Text = text;
            _parts = parts;
        }

        public object? ObjectValue => EvaluateExpression(_parts);

        IReadOnlyList<ExcelFormulaPartBase> ICompositeExcelFormulaPart.Parts => _parts;

        public override string Value => FormatResult(ObjectValue);

        public override string Text { get; }
    }
}
