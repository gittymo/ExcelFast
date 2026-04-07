namespace ExcelFast;

internal interface ICompositeExcelFormulaPart
{
    IReadOnlyList<ExcelFormulaPartBase> Parts { get; }
}
