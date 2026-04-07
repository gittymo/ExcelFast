namespace ExcelFast;

public interface IExcelCellListener
{
    public void CellValueChanged(ExcelCell cell);
    public void CellDeleted(ExcelCell cell);
    public void CellAdded(ExcelCell cell);
}