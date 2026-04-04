namespace ExcelFast;

/// <summary>
/// A worksheet function call in a formula, e.g. <c>SUM(A1:A10)</c> or
/// <c>IF(A1&gt;0,"Yes","No")</c>.
/// <see cref="Value"/> returns the complete call text including arguments.
/// </summary>
public sealed class ExcelFormulaFunctionPart : ExcelFormulaPartBase
{
    public ExcelFormulaFunctionPart(string functionName, string rawArguments, ExcelWorksheet worksheet)
    {
        ArgumentNullException.ThrowIfNull(functionName);
        ArgumentNullException.ThrowIfNull(rawArguments);
        FunctionName = functionName;
        RawArguments = rawArguments;
    }

    /// <summary>The function name, e.g. <c>"SUM"</c> or <c>"IF"</c>.</summary>
    public string FunctionName { get; }

    /// <summary>
    /// The raw, unparsed argument list as it appears between the parentheses,
    /// e.g. <c>"A1:A10, 2"</c>.  Parse these recursively with
    /// <see cref="ExcelFormula.ParseParts"/> if deeper analysis is needed.
    /// </summary>
    public string RawArguments { get; }

    /// <inheritdoc/>
    /// <remarks>Returns the complete call text, e.g. <c>"SUM(A1:A10)"</c>.</remarks>
    public override string Value => $"{FunctionName}({RawArguments})";
}
