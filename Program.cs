using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using System.Text;

public class PathStatistic
{
    public string Path { get; set; }
    public int FileCount { get; set; }
    public int TotalOccurrences { get; set; }
    public HashSet<string> UniqueExamples { get; set; } = new HashSet<string>();
}

class Program
{
    static void Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;

        string inputPath = @"C:\Users\Admin\OneDrive\Documents\xmlfile";

        string outputExcelPath = @"C:\Users\Admin\Desktop\Output_Analysis_MultiEx.xlsx";

        try
        {
            string[] files; 
            if (File.Exists(inputPath)) files = new string[] { inputPath }; 
            else if (Directory.Exists(inputPath)) files = Directory.GetFiles(inputPath, "*.xml");
            else { Console.WriteLine($"ไม่พบ: {inputPath}"); return; }

            int totalFiles = files.Length;
            Console.WriteLine($"กำลังประมวลผล {totalFiles} ไฟล์...");

            var statsMap = new Dictionary<string, PathStatistic>();


            foreach (var filePath in files)
            {
                try
                {
                    XDocument doc = XDocument.Load(filePath);
                    var flatItems = new List<(string Path, string Value)>();
                    FlattenXml(doc.Root, doc.Root.Name.LocalName, flatItems);

                    var uniquePathsInFile = flatItems.Select(x => x.Path).Distinct().ToList();

                    foreach (var item in flatItems)
                    {
                        if (!statsMap.ContainsKey(item.Path))
                        {
                            statsMap[item.Path] = new PathStatistic { Path = item.Path };
                        }

                        var stat = statsMap[item.Path];

                        if (stat.UniqueExamples.Count < 10)
                        {
                            if (!string.IsNullOrWhiteSpace(item.Value))
                            {
                                stat.UniqueExamples.Add(item.Value.Trim());
                            }
                        }

                        stat.TotalOccurrences++;
                    }


                    foreach (var p in uniquePathsInFile)
                    {
                        if (statsMap.ContainsKey(p)) statsMap[p].FileCount++;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error ({Path.GetFileName(filePath)}): {ex.Message}");
                }
            }


            Console.WriteLine("กำลังสร้าง Excel...");
            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("Data Profile");

                string[] headers = { "path", "files_with_", "pct_files", "avg_file", "example_" };
                for (int i = 0; i < headers.Length; i++) worksheet.Cell(1, i + 1).Value = headers[i];

                var headerRange = worksheet.Range(1, 1, 1, headers.Length);
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Fill.BackgroundColor = XLColor.Orange;

                int row = 2;
                foreach (var kvp in statsMap)
                {
                    var stat = kvp.Value;

                    double pct = (totalFiles > 0) ? (double)stat.FileCount / totalFiles : 0;
                    double avgCount = (stat.FileCount > 0) ? (double)stat.TotalOccurrences / stat.FileCount : 0;


                    string joinedExamples = string.Join(" | ", stat.UniqueExamples);

                    worksheet.Cell(row, 1).Value = stat.Path;
                    worksheet.Cell(row, 2).Value = stat.FileCount;
                    worksheet.Cell(row, 3).Value = pct;
                    worksheet.Cell(row, 4).Value = avgCount;
                    worksheet.Cell(row, 5).Value = joinedExamples;
                    row++;
                }

                worksheet.Column(3).Style.NumberFormat.Format = "0%";
                worksheet.Column(4).Style.NumberFormat.Format = "0.00";
                worksheet.Columns().AdjustToContents();
                workbook.SaveAs(outputExcelPath);
            }

            Console.WriteLine($"เสร็จเรียบร้อย! ไฟล์อยู่ที่: {outputExcelPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }


    static void FlattenXml(XElement element, string currentPath, List<(string Path, string Value)> results)
    {
        if (!element.HasElements)
        {
            if (!string.IsNullOrWhiteSpace(element.Value))
            {
                results.Add((currentPath, element.Value));
            }
        }
        else
        {
            foreach (var child in element.Elements())
            {
                string newPath = $"{currentPath}/{child.Name.LocalName}";
                FlattenXml(child, newPath, results);
            }
        }
    }
}