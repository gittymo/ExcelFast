namespace ExcelFast;

using DocumentFormat.OpenXml.Packaging;
using PdfSharp.Pdf;

public sealed class ExcelDocument : IExcelCellListener, IDisposable
{
    public ExcelDocument(string filepath)
    {
        _spreadsheetDocument = SpreadsheetDocument.Open(filepath, true);
        _sharedStrings = new ExcelSharedStrings(this);
        _worksheets = new ExcelWorksheets(this, _spreadsheetDocument);
    }

    public ExcelWorksheets Worksheets => _worksheets;

    public ExcelSharedStrings SharedStrings => _sharedStrings;

    public PdfDocument RenderPdf(ExcelPdfPageLayoutManifest manifest)
    {
        ArgumentNullException.ThrowIfNull(manifest);
        return new ExcelPdfRenderer().Render(this, manifest);
    }

    public void SaveAsPdf(string filepath, ExcelPdfPageLayoutManifest manifest)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filepath);
        ArgumentNullException.ThrowIfNull(manifest);
        new ExcelPdfRenderer().Save(this, filepath, manifest);
    }

    internal ExcelWorksheets _worksheets = null!;
    private ExcelSharedStrings _sharedStrings;
    internal SpreadsheetDocument _spreadsheetDocument;

    public void Dispose()
    {
        // Save any changes to the shared strings before saving the worksheets, as the worksheets may reference shared strings and we want to make sure any changes to the shared strings are saved before the worksheets are saved.
        _sharedStrings.Save();
        // Make sure to save any changes to the worksheets before disposing of the document.
        _worksheets.Save();
        // Dispose of the underlying SpreadsheetDocument to release any resources and save changes to the file.
        _spreadsheetDocument.Dispose();
    }

    public void CellDeleted(ExcelCell cell)
    {
        // Look in the shared strings cache to see if any of the strings have this cell as a dependency.
        // If so, we need to remove this cell from the list.
        _sharedStrings.CellDeleted(cell);
    }

    public void CellAdded(ExcelCell cell)
    {
        // Look in the shared strings cache to see if any of the strings have this cell as a dependency.
        // If so, we need to add this cell to the list.
        _sharedStrings.CellAdded(cell);
    }

    public void CellValueChanged(ExcelCell cell)
    {
        // Look in the shared strings cache to see if any of the strings have this cell as a dependency.
        // If so, we need to update the value of this cell in the list of dependencies for that shared string.
        _sharedStrings.CellValueChanged(cell);
    }
}
