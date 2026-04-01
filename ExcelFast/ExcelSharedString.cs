namespace ExcelFast;

public sealed class ExcelSharedString
{
    public ExcelSharedString(string value, int? originalIndex)
    {
        Value = value;
        OriginalIndex = originalIndex;
    }

    public static implicit operator string(ExcelSharedString sharedString) => sharedString.Value;

    public override string ToString() => Value;

    public List<ExcelCell> Usages => _usages;

    public string Value { get; set;}
    public int? OriginalIndex { get; internal set; }
    private List<ExcelCell> _usages = new List<ExcelCell>();
}