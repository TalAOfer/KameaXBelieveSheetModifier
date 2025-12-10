using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using ClosedXML.Excel;

namespace CSVConverter
{
    public class ExcelWriter
    {
        public event Action<string>? LogMessage;

        /// <summary>
        /// Exports data to Excel file with multiple worksheets
        /// </summary>
        public void ExportToExcel<TMetadata, TContributor>(
            List<TMetadata> metadataList,
            List<TContributor> contributorList,
            string filePath,
            string metadataSheetName = "Metadata",
            string contributorSheetName = "Contributors")
        {
            try
            {
                using (var workbook = new XLWorkbook())
                {
                    // Add Metadata worksheet
                    var metadataSheet = workbook.Worksheets.Add(metadataSheetName);
                    WriteDataToWorksheet(metadataSheet, metadataList);
                    Log($"Added '{metadataSheetName}' worksheet with {metadataList.Count} rows");

                    // Add Contributors worksheet
                    var contributorSheet = workbook.Worksheets.Add(contributorSheetName);
                    WriteDataToWorksheet(contributorSheet, contributorList);
                    Log($"Added '{contributorSheetName}' worksheet with {contributorList.Count} rows");

                    // Auto-fit columns for better readability
                    metadataSheet.Columns().AdjustToContents();
                    contributorSheet.Columns().AdjustToContents();

                    // Format headers (bold)
                    metadataSheet.Row(1).Style.Font.Bold = true;
                    contributorSheet.Row(1).Style.Font.Bold = true;

                    // Freeze header rows
                    metadataSheet.SheetView.FreezeRows(1);
                    contributorSheet.SheetView.FreezeRows(1);

                    // Save the workbook
                    workbook.SaveAs(filePath);
                    Log($"Excel file saved: {Path.GetFileName(filePath)}");
                }
            }
            catch (Exception ex)
            {
                Log($"ERROR: Failed to create Excel file - {ex.Message}");
                throw new Exception($"Failed to create Excel file: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Writes a list of objects to an Excel worksheet
        /// </summary>
        private void WriteDataToWorksheet<T>(IXLWorksheet worksheet, List<T> dataList)
        {
            if (dataList == null || dataList.Count == 0)
            {
                // Just write headers for empty data
                var type = typeof(T);
                var fields = type.GetFields(BindingFlags.Public | BindingFlags.Instance);

                for (int i = 0; i < fields.Length; i++)
                {
                    worksheet.Cell(1, i + 1).Value = fields[i].Name;
                }
                return;
            }

            var dataType = typeof(T);
            var dataFields = dataType.GetFields(BindingFlags.Public | BindingFlags.Instance);

            // Write header row
            for (int i = 0; i < dataFields.Length; i++)
            {
                worksheet.Cell(1, i + 1).Value = dataFields[i].Name;
            }

            // Write data rows
            int rowIndex = 2;
            foreach (var item in dataList)
            {
                for (int i = 0; i < dataFields.Length; i++)
                {
                    var field = dataFields[i];
                    var value = field.GetValue(item);

                    if (value != null)
                    {
                        // Handle different data types appropriately
                        if (value is string strValue)
                        {
                            worksheet.Cell(rowIndex, i + 1).Value = strValue;
                        }
                        else if (value is int intValue)
                        {
                            worksheet.Cell(rowIndex, i + 1).Value = intValue;
                        }
                        else if (value is double doubleValue)
                        {
                            worksheet.Cell(rowIndex, i + 1).Value = doubleValue;
                        }
                        else if (value is DateTime dateValue)
                        {
                            worksheet.Cell(rowIndex, i + 1).Value = dateValue;
                        }
                        else if (value is bool boolValue)
                        {
                            worksheet.Cell(rowIndex, i + 1).Value = boolValue;
                        }
                        else
                        {
                            // Fallback to string representation
                            worksheet.Cell(rowIndex, i + 1).Value = value.ToString();
                        }
                    }
                }
                rowIndex++;
            }
        }

        private void Log(string message)
        {
            LogMessage?.Invoke(message);
        }
    }
}
