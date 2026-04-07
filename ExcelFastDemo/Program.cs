using ExcelFast;

using ExcelDocument document = new ExcelDocument("test.xlsx");
document.Worksheets["Sheet1"]["A4"] = 55;
document.Worksheets["Sheet1"]["A5"] = document.Worksheets["Sheet1"]["A4"];
document.Worksheets["Sheet1"]["B5"] = "Boobies!";
document.Worksheets["Sheet1"][6] = document.Worksheets["Sheet1"][5];
document.Worksheets["Sheet1"]["B1:C3"] = "Range Value";
document.Worksheets["Sheet1"][5].Delete();
document.Worksheets["Sheet1"]["B5"].Formula = "MAX(A3*2,50)";
ExcelWorksheet sheet2;
if (!document.Worksheets.Any(ws => ws.Name == "Sheet2"))
{
    sheet2 = document.Worksheets.Add("Sheet2");
}
else
{
    sheet2 = document.Worksheets["Sheet2"];
}
sheet2["A1"] = "Hello, World!";
document.SaveAsPdf("test.pdf", new ExcelPdfPageLayoutManifest().AddWorksheet("Sheet1", "B").AddWorksheet("Sheet2"));
Console.WriteLine(document.Worksheets["Sheet1"]["A5"] < 100);