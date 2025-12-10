using System;
using System.IO;
using System.Text;
using ClosedXML.Excel;

namespace CSVConverter
{
    public class ExcelReader
    {
        public event Action<string>? LogMessage;

        /// <summary>
        /// Converts an Excel file (.xlsx) to CSV-UTF8 format
        /// </summary>
        /// <param name="excelFilePath">Path to the Excel file</param>
        /// <returns>CSV content as string with UTF-8 encoding</returns>
        public string ConvertExcelToCsv(string excelFilePath)
        {
            try
            {
                Log($"Reading Excel file: {Path.GetFileName(excelFilePath)}");

                using (var workbook = new XLWorkbook(excelFilePath))
                {
                    // Find the worksheet with data (expected 25 columns)
                    IXLWorksheet? worksheet = FindDataWorksheet(workbook);

                    if (worksheet == null)
                    {
                        throw new Exception("Could not find a worksheet with the expected data format (25 columns). Check if the Excel file has the correct structure.");
                    }

                    Log($"Processing worksheet: {worksheet.Name}");

                    // Get the used range (only cells with data)
                    var range = worksheet.RangeUsed();

                    if (range == null)
                    {
                        throw new Exception("Worksheet is empty");
                    }

                    var csv = new StringBuilder();
                    int rowCount = range.RowCount();
                    int columnCount = range.ColumnCount();

                    Log($"Found {rowCount} rows and {columnCount} columns");

                    // Process each row
                    for (int row = 1; row <= rowCount; row++)
                    {
                        var rowValues = new StringBuilder();
                        bool isFirstColumn = true;

                        for (int col = 1; col <= columnCount; col++)
                        {
                            if (!isFirstColumn)
                            {
                                rowValues.Append(',');
                            }

                            var cell = worksheet.Cell(row, col);
                            string cellValue = GetCellValueAsString(cell);

                            // Escape CSV special characters
                            cellValue = EscapeCsvValue(cellValue);

                            rowValues.Append(cellValue);
                            isFirstColumn = false;
                        }

                        csv.AppendLine(rowValues.ToString());
                    }

                    Log($"Successfully converted Excel to CSV ({rowCount} rows)");
                    return csv.ToString();
                }
            }
            catch (Exception ex)
            {
                Log($"ERROR: Failed to read Excel file - {ex.Message}");
                throw new Exception($"Failed to read Excel file: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Gets the cell value as a string, handling different data types
        /// </summary>
        private string GetCellValueAsString(IXLCell cell)
        {
            if (cell.IsEmpty())
                return string.Empty;

            try
            {
                // Handle different cell types
                if (cell.DataType == XLDataType.DateTime)
                {
                    // Return date as-is (Excel format)
                    return cell.GetValue<DateTime>().ToString("yyyy-MM-dd HH:mm:ss");
                }
                else if (cell.DataType == XLDataType.Number)
                {
                    // Check if it's actually a date stored as number
                    if (cell.Style.NumberFormat.Format.Contains("d") ||
                        cell.Style.NumberFormat.Format.Contains("m") ||
                        cell.Style.NumberFormat.Format.Contains("y"))
                    {
                        try
                        {
                            return cell.GetValue<DateTime>().ToString("yyyy-MM-dd HH:mm:ss");
                        }
                        catch
                        {
                            // If date conversion fails, return as number
                            return cell.GetValue<double>().ToString();
                        }
                    }

                    // Return number (preserve precision)
                    double number = cell.GetValue<double>();

                    // If it's a whole number, don't include decimals
                    if (number == Math.Floor(number))
                        return number.ToString("0");
                    else
                        return number.ToString();
                }
                else if (cell.DataType == XLDataType.Boolean)
                {
                    return cell.GetValue<bool>().ToString();
                }
                else
                {
                    // Text or other types - get as string
                    return cell.GetString().Trim();
                }
            }
            catch
            {
                // Fallback: just get the string representation
                return cell.GetString().Trim();
            }
        }

        /// <summary>
        /// Escapes special CSV characters (quotes, commas, newlines)
        /// </summary>
        private string EscapeCsvValue(string value)
        {
            if (string.IsNullOrEmpty(value))
                return string.Empty;

            // Check if value needs to be quoted
            bool needsQuotes = value.Contains(",") ||
                              value.Contains("\"") ||
                              value.Contains("\n") ||
                              value.Contains("\r");

            if (!needsQuotes)
                return value;

            // Escape existing quotes by doubling them
            value = value.Replace("\"", "\"\"");

            // Wrap in quotes
            return $"\"{value}\"";
        }

        /// <summary>
        /// Saves Excel file as CSV-UTF8 to a file
        /// </summary>
        public void ConvertAndSaveAsCsv(string excelFilePath, string csvOutputPath)
        {
            string csvContent = ConvertExcelToCsv(excelFilePath);

            // Write with UTF-8 encoding with BOM (for proper Hebrew support)
            var utf8WithBom = new UTF8Encoding(true);
            File.WriteAllText(csvOutputPath, csvContent, utf8WithBom);

            Log($"CSV file saved: {Path.GetFileName(csvOutputPath)}");
        }

        /// <summary>
        /// Finds the worksheet that contains the actual data (25 columns expected)
        /// </summary>
        private IXLWorksheet? FindDataWorksheet(IXLWorkbook workbook)
        {
            const int EXPECTED_COLUMNS = 25;

            Log($"Searching for data worksheet (expected {EXPECTED_COLUMNS} columns)...");

            // First, try to find a worksheet with exactly 25 columns
            foreach (var worksheet in workbook.Worksheets)
            {
                var range = worksheet.RangeUsed();
                if (range != null)
                {
                    int columnCount = range.ColumnCount();
                    Log($"  - Worksheet '{worksheet.Name}': {columnCount} columns");

                    if (columnCount == EXPECTED_COLUMNS)
                    {
                        Log($"  ✓ Found data worksheet: '{worksheet.Name}'");
                        return worksheet;
                    }
                }
            }

            // If no exact match, try to find one with at least 20 columns (close enough)
            Log($"No worksheet with exactly {EXPECTED_COLUMNS} columns found, looking for closest match...");

            IXLWorksheet? bestMatch = null;
            int closestColumnCount = 0;

            foreach (var worksheet in workbook.Worksheets)
            {
                var range = worksheet.RangeUsed();
                if (range != null)
                {
                    int columnCount = range.ColumnCount();

                    // Find the worksheet with the most columns (likely the data sheet)
                    if (columnCount >= 20 && columnCount > closestColumnCount)
                    {
                        closestColumnCount = columnCount;
                        bestMatch = worksheet;
                    }
                }
            }

            if (bestMatch != null)
            {
                Log($"  ⚠ Using worksheet '{bestMatch.Name}' with {closestColumnCount} columns (expected {EXPECTED_COLUMNS})");
            }

            return bestMatch;
        }

        private void Log(string message)
        {
            LogMessage?.Invoke(message);
        }
    }
}
