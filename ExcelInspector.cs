using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;

namespace CSVConverter
{
    /// <summary>
    /// Diagnostic tool to inspect Excel template structure
    /// </summary>
    public static class ExcelInspector
    {
        private const string TEMPLATE_PATH = @"C:\Users\Talof\Desktop\METADATA-NEW-TEMPLATE-EN - Copy - Copy.xlsx";

        public static string InspectTemplate()
        {
            var report = new System.Text.StringBuilder();

            try
            {
                using (var workbook = new XLWorkbook(TEMPLATE_PATH))
                {
                    report.AppendLine("=== EXCEL TEMPLATE INSPECTION ===");
                    report.AppendLine($"File: {TEMPLATE_PATH}");
                    report.AppendLine();

                    // List all worksheets
                    report.AppendLine("--- WORKSHEETS ---");
                    foreach (var sheet in workbook.Worksheets)
                    {
                        report.AppendLine($"  - {sheet.Name} ({sheet.RowsUsed().Count()} rows, {sheet.ColumnsUsed().Count()} cols)");
                    }
                    report.AppendLine();

                    // Inspect Metadatas sheet
                    var metadataSheet = workbook.Worksheet("Metadatas");
                    if (metadataSheet != null)
                    {
                        report.AppendLine("--- METADATAS SHEET HEADERS (Row 2) ---");
                        var headerRow = metadataSheet.Row(2);
                        for (int col = 1; col <= Math.Min(15, metadataSheet.ColumnsUsed().Count()); col++)
                        {
                            var header = headerRow.Cell(col).GetString();
                            report.AppendLine($"  Col {col}: {header}");
                        }
                        report.AppendLine();

                        // Check data validation on Genre column (10) and Sub Genre column (11)
                        report.AppendLine("--- DATA VALIDATION ---");

                        var genreCell = metadataSheet.Cell(3, 10);
                        report.AppendLine($"Genre Cell (J3) Has Validation: {genreCell.HasDataValidation}");
                        if (genreCell.HasDataValidation)
                        {
                            var validation = genreCell.GetDataValidation();
                            report.AppendLine($"  Type: {validation.AllowedValues}");
                            report.AppendLine($"  Value/Formula: {validation.Value}");
                        }
                        report.AppendLine();

                        var subGenreCell = metadataSheet.Cell(3, 11);
                        report.AppendLine($"Sub Genre Cell (K3) Has Validation: {subGenreCell.HasDataValidation}");
                        if (subGenreCell.HasDataValidation)
                        {
                            var validation = subGenreCell.GetDataValidation();
                            report.AppendLine($"  Type: {validation.AllowedValues}");
                            report.AppendLine($"  Value/Formula: {validation.Value}");
                        }
                        report.AppendLine();
                    }

                    // Check for Lists sheet
                    var listsSheet = workbook.Worksheets.FirstOrDefault(w =>
                        w.Name.Equals("Lists", StringComparison.OrdinalIgnoreCase) ||
                        w.Name.Equals("Data", StringComparison.OrdinalIgnoreCase) ||
                        w.Name.Equals("Validations", StringComparison.OrdinalIgnoreCase));

                    if (listsSheet != null)
                    {
                        report.AppendLine($"--- {listsSheet.Name.ToUpper()} SHEET ---");
                        report.AppendLine("Headers (Row 1):");
                        var headerRow = listsSheet.Row(1);
                        for (int col = 1; col <= listsSheet.ColumnsUsed().Count(); col++)
                        {
                            var header = headerRow.Cell(col).GetString();
                            if (!string.IsNullOrEmpty(header))
                            {
                                // Count how many values in this column
                                int valueCount = 0;
                                for (int row = 2; row <= Math.Min(100, listsSheet.RowsUsed().Count()); row++)
                                {
                                    if (!string.IsNullOrWhiteSpace(listsSheet.Cell(row, col).GetString()))
                                        valueCount++;
                                }
                                report.AppendLine($"  Col {col}: {header} ({valueCount} values)");
                            }
                        }
                    }

                    // Try to extract genres using the same method as GenreData
                    report.AppendLine();
                    report.AppendLine("--- GENRE EXTRACTION TEST ---");
                    try
                    {
                        var genresRange = workbook.NamedRange("genres");
                        if (genresRange != null)
                        {
                            report.AppendLine("Found named range 'genres':");
                            var genres = new List<string>();
                            foreach (var cell in genresRange.Ranges.SelectMany(r => r.CellsUsed()))
                            {
                                var value = cell.GetString().Trim();
                                if (!string.IsNullOrEmpty(value))
                                {
                                    genres.Add(value);
                                }
                            }
                            report.AppendLine($"  Extracted {genres.Count} genres:");
                            foreach (var genre in genres.Take(10))
                            {
                                report.AppendLine($"    - {genre}");
                            }
                            if (genres.Count > 10)
                                report.AppendLine($"    ... and {genres.Count - 10} more");
                        }
                        else
                        {
                            report.AppendLine("Named range 'genres' not found");
                        }
                    }
                    catch (Exception ex)
                    {
                        report.AppendLine($"Error extracting genres: {ex.Message}");
                    }

                    // Check all other sheets for potential genre data
                    report.AppendLine();
                    report.AppendLine("--- OTHER SHEETS INSPECTION ---");
                    foreach (var sheet in workbook.Worksheets)
                    {
                        if (sheet.Name.Equals("Metadatas", StringComparison.OrdinalIgnoreCase) ||
                            sheet.Name.Equals("Contributors", StringComparison.OrdinalIgnoreCase))
                            continue;

                        report.AppendLine($"\nSheet: {sheet.Name}");
                        if (sheet.RowsUsed().Count() > 0)
                        {
                            var firstRow = sheet.Row(1);
                            report.AppendLine("  First row:");
                            for (int col = 1; col <= Math.Min(10, sheet.ColumnsUsed().Count()); col++)
                            {
                                var value = firstRow.Cell(col).GetString();
                                if (!string.IsNullOrEmpty(value))
                                    report.AppendLine($"    {col}: {value}");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                report.AppendLine($"ERROR: {ex.Message}");
                report.AppendLine(ex.StackTrace);
            }

            return report.ToString();
        }
    }
}
