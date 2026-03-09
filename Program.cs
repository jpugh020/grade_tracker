// See https://aka.ms/new-console-template for more information


using Excel = Microsoft.Office.Interop.Excel;

void GetWorkbook()
{
    string[] lines = System.IO.File.ReadAllLines("./class-gradebook.csv"); 
    for (int i = 1; i < lines.Length; i++)
    {
        Console.WriteLine(lines[i]);
    }

}


GetWorkbook();