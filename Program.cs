using Excel = ClosedXML.Excel;


string[] LoadUpdate()
{
    string[] lines = System.IO.File.ReadAllLines("./class-gradebook.csv"); 
    for (int i = 0; i < lines.Length; i++)
    {
        Console.WriteLine(lines[i]);
    }
    return lines;
}

    Excel.Application excelApp = new Excel.Application();

    excelApp.Visible = false;
    excelApp.ScreenUpdating = false;
    excelApp.DisplayAlerts = false;

    string excelPath = @"./Attendance-and-Benchmarks.xlsb.xlsx";
    Excel.Workbook workbook = excelApp.Workbooks.Open(excelPath);

    LoadUpdate();



public class UpdateRecord {

    public string? ItemName {get; set;}
    public string? Status {get; set;}
    public int? ReadinessScore {get; set;}
}
