using ClosedXML.Excel;
using System.Text.RegularExpressions;

static string[] LoadGradebookUpdate()
{
    return System.IO.File.ReadAllLines("./class-gradebook.csv"); 
}

static string[] LoadBenchmarkUpdate()
{
     return System.IO.File.ReadAllLines("./mastery-gradebook.csv");
}

string excelPath = @"./Attendance-and-Benchmarks.xlsx";
string[] gradebookUpdate = LoadGradebookUpdate();
string[] masteryUpdate = LoadBenchmarkUpdate();

using (var workbook = new XLWorkbook(excelPath))
{
    var benchmark = workbook.Worksheet("Benchmark Information");
    var attendance = workbook.Worksheet("Attendance");
    var mastery = workbook.Worksheet("Practice Exam Mastery");

    for (int i = 0; i < gradebookUpdate.Length; i++)
    {
        var gradebookCol = gradebookUpdate[i].Split(',');
        for (int j = 1; j < gradebookCol.Length; j++)
        {
        if (i == 0)
            {
                benchmark.Cell(1, j).Value = gradebookCol[j-1];
                benchmark.Cell(i+1, j).Style.Border.BottomBorder = XLBorderStyleValues.Thick;
            }
       if (i > 0)
            {
                string cleanText = gradebookCol[j].Trim().Replace("%", "");
                if (cleanText == "")
                {
                    benchmark.Cell(i+1, j).Value = "Not Completed";
                    benchmark.Cell(i+1, j).Style.Fill.BackgroundColor = XLColor.Yellow;                        
                }
                else if (int.TryParse(cleanText, out int score))
                {
                    if (score >= 80)
                    {
                        benchmark.Cell(i+1, j).Value = "Yes";
                        benchmark.Cell(i+1, j).Style.Fill.BackgroundColor = XLColor.LightGreen;
                    } else
                    {
                        benchmark.Cell(i+1, j).Value = "No";
                        benchmark.Cell(i+1, j).Style.Fill.BackgroundColor = XLColor.LightPink;
                    }
                }
            }
            
        }
    }

    // 1. Bring back your custom row tracker to prevent blank rows in Excel
int excelRow = 1; 

// 2. We will use this to remember how many columns the headers have
int expectedCols = 0; 

for (int k = 0; k < masteryUpdate.Length; k++)
{
    // THE GHOST STUDENT FIX: Skip the Canvas "Points Possible" row entirely!
    if (masteryUpdate[k].Contains("possible_")) 
    {
        continue; 
    }

    var masteryCol = Regex.Split(masteryUpdate[k], ",(?=(?:[^\"]*\"[^\"]*\")*[^\"]*$)");
    
    // THE SPILLOVER FIX: Lock in the expected column count from the header row
    if (k == 0)
    {
        expectedCols = masteryCol.Length;
    }

    // Force the loop to stop at the edge of your headers, ignoring extra commas at the end
    int loopLimit = Math.Min(masteryCol.Length, expectedCols);

    for (int l = 0; l < loopLimit; l++)
    {
        // Clean the text for all rows
        string cleanText = masteryCol[l].Trim().Replace("\"", "");

        if (k == 0)
        {
            // Note: We are using excelRow now instead of k+1!
            mastery.Cell(excelRow, l + 1).Value = cleanText;
            mastery.Cell(excelRow, l + 1).Style.Border.BottomBorder = XLBorderStyleValues.Thick;
        }
        else // k > 0
        {
            string scoreText = cleanText.Replace("%", "");

            if (scoreText == "")
            {
                mastery.Cell(excelRow, l + 1).Value = "Not Completed";
                mastery.Cell(excelRow, l + 1).Style.Fill.BackgroundColor = XLColor.Yellow;                        
            }
            else if (int.TryParse(scoreText, out int score))
            {
                if (score >= 90)
                {
                    mastery.Cell(excelRow, l + 1).Value = "Yes";
                    mastery.Cell(excelRow, l + 1).Style.Fill.BackgroundColor = XLColor.LightGreen;
                } 
                else
                {
                    mastery.Cell(excelRow, l + 1).Value = "No";
                    mastery.Cell(excelRow, l + 1).Style.Fill.BackgroundColor = XLColor.LightPink;
                }
            }
            else 
            {
                // Writes the Student Names in Column A
                mastery.Cell(excelRow, l + 1).Value = cleanText;
            }
        }
    }

    var cellsToFormat = mastery.CellsUsed(c => c.Value.ToString().Trim() == "Ready" || c.Value.ToString().Trim() == "Not Yet");

    foreach (var cell in cellsToFormat)
        {
            string value = cell.Value.ToString().Trim();

            if (value == "Ready")
            {
                cell.Style.Fill.BackgroundColor = XLColor.LightGreen;
                cell.Style.Font.Bold = true;
            } else if (value == "Not Yet")
            {
                cell.Style.Fill.BackgroundColor = XLColor.LightPink;
                cell.Style.Font.Bold = false;
            }
        }
    
    // Advance the Excel row tracker ONLY after we finish a valid CSV row
    excelRow++; 
}
    

    workbook.Save();

}
