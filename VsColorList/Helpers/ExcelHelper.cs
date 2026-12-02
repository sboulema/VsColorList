using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using VsColorList.Models;

namespace VsColorList.Helpers
{
    public static class ExcelHelper
    {
        public static string WriteToExcel(List<ColorItem> colors)
        {
            var path = Path.Combine(Path.GetTempPath(), "VsColorList") + ".xlsx";

            if (File.Exists(path))
            {
                File.Delete(path);
            }

            using (var workbook = new XLWorkbook())
            {
                AddWorkSheet(workbook, colors, "ThemeColors");
                workbook.SaveAs(path);
            }

            return path;
        }

        private static void AddWorkSheet(IXLWorkbook workbook, List<ColorItem> colors, string title)
        {
            var worksheet = workbook.Worksheets.Add(title);
            var themes = colors
                .SelectMany(color => color.Colors.Keys)
                .Distinct()
                .OrderBy(theme => theme)
                .ToList();

            worksheet.Cell(1, 1).Value = "Name";
            worksheet.Cell(1, 2).Value = "Value type";
            worksheet.Cell(1, 3).Value = "Category";

            for (var i = 0; i < themes.Count; i++)
            {
                worksheet.Cell(1, i + 4).Value = themes[i];
            }

            worksheet.Row(1).Style.Font.Bold = true;
            worksheet.Row(1).SetAutoFilter();

            for (var row = 0; row < colors.Count; row++)
            {
                var color = colors[row];
                var excelRow = row + 2;

                worksheet.Cell(excelRow, 1).Value = color.Name;
                worksheet.Cell(excelRow, 2).Value = color.Type;
                worksheet.Cell(excelRow, 3).Value = color.Category.HasValue ? color.Category.Value.ToString() : string.Empty;

                for (var column = 0; column < themes.Count; column++)
                {
                    Color value;

                    if (!color.Colors.TryGetValue(themes[column], out value))
                    {
                        continue;
                    }

                    var cell = worksheet.Cell(excelRow, column + 4);
                    cell.Value = ToHexARGB(value);
                    cell.Style.Fill.PatternType = XLFillPatternValues.Solid;
                    cell.Style.Fill.BackgroundColor = XLColor.FromArgb(value.ToArgb());
                }
            }

            worksheet.Columns().AdjustToContents();
        }

        private static string ToHexARGB(Color color)
        {
            return "#" + color.A.ToString("X2") + color.R.ToString("X2") + color.G.ToString("X2") + color.B.ToString("X2");
        }
    }
}
