using System;
using System.Collections.Generic;
using System.Linq;

namespace CSVConverter
{
    public class CSVReader
    {
        public List<InputRow> ProcessedInputSheet { get; private set; } = new();
        private string csvContent = string.Empty;
        public event Action<string>? LogMessage;

        // Expected column names for better error reporting
        private readonly string[] expectedColumns = {
            "Track Number", "Track Classification", "Input Date", "Unix Date", "Track Title",
            "Track Length", "Album Name", "Artist Name", "Extra Primary Artist Name",
            "Extra Primary Artist Spotify Link", "Featuring Artist Name", "Featuring Artist Spotify Link",
            "Social Media Preview Timing", "Producers", "Authors", "Composers", "Arrangers",
            "Production Year", "Master Owner", "Genre", "Track Type", "Lyrical/Instrumental",
            "Is Explicit", "ISRC", "UPC"
        };

        public class InputRow
        {
            public string TrackNumber { get; set; } = string.Empty;
            public string TrackClassification { get; set; } = string.Empty;
            public string InputDate { get; set; } = string.Empty;
            public string UnixDate { get; set; } = string.Empty;
            public string TrackTitle { get; set; } = string.Empty;
            public string TrackLength { get; set; } = string.Empty;
            public string AlbumName { get; set; } = string.Empty;
            public string ArtistName { get; set; } = string.Empty;
            public string ExtraPrimaryArtist_Name { get; set; } = string.Empty;
            public string ExtraPrimaryArtist_LinkToSpotify { get; set; } = string.Empty;
            public string FeaturingArtist_Name { get; set; } = string.Empty;
            public string FeaturingArtist_LinkToSpotify { get; set; } = string.Empty;
            public string SocialMediaPreviewTiming { get; set; } = string.Empty;
            public string Producers { get; set; } = string.Empty;
            public string Authors { get; set; } = string.Empty;
            public string Composers { get; set; } = string.Empty;
            public string Arrangers { get; set; } = string.Empty;
            public string ProductionYear { get; set; } = string.Empty;
            public string MasterOwner { get; set; } = string.Empty;
            public string Genre { get; set; } = string.Empty;
            public string TrackType { get; set; } = string.Empty;
            public string LyricalOrInstrumental { get; set; } = string.Empty;
            public string IsExplicit { get; set; } = string.Empty;
            public string Isrc { get; set; } = string.Empty;
            public string Upc { get; set; } = string.Empty;
        }

        public void SetCSV(string content)
        {
            csvContent = content;
        }

        public bool ReadCSVFromString()
        {
            ProcessedInputSheet.Clear();

            if (string.IsNullOrEmpty(csvContent))
            {
                Log("ERROR: CSV content is empty");
                return false;
            }

            // Parse CSV properly handling multi-line cells
            var allRows = ParseCSVContent(csvContent);

            if (allRows.Count <= 1)
            {
                Log("ERROR: CSV file is empty or contains only header");
                return false;
            }

            int validRowCount = 0;
            int errorCount = 0;

            // Skip the header row (first line)
            for (int i = 1; i < allRows.Count; i++)
            {
                string[] values = allRows[i];

                // Check if the row is effectively empty (all cells are empty)
                if (IsEmptyRow(values))
                {
                    continue;
                }

                // Check if we have the expected number of values
                if (values.Length < 25)
                {
                    errorCount++;
                    LogColumnMismatch(values, i + 1);
                    continue;
                }

                try
                {
                    InputRow row = new InputRow
                    {
                        TrackNumber = values[0],
                        TrackClassification = values[1],
                        InputDate = ValidateAndFixDate(values[2], i, "inputDate"),
                        UnixDate = ValidateAndFixUnixDate(values[3], i, "unixDate"),
                        TrackTitle = values[4],
                        TrackLength = values[5],
                        AlbumName = values[6],
                        ArtistName = values[7],
                        ExtraPrimaryArtist_Name = values[8],
                        ExtraPrimaryArtist_LinkToSpotify = values[9],
                        FeaturingArtist_Name = values[10],
                        FeaturingArtist_LinkToSpotify = values[11],
                        SocialMediaPreviewTiming = ValidateAndFixPreviewTime(values[12], i, "socialMediaPreviewTiming"),
                        Producers = values[13],
                        Authors = values[14],
                        Composers = values[15],
                        Arrangers = values[16],
                        ProductionYear = ValidateAndFixYear(values[17], i, "productionYear"),
                        MasterOwner = values[18],
                        Genre = values[19],
                        TrackType = values[20],
                        LyricalOrInstrumental = values[21],
                        IsExplicit = values[22],
                        Isrc = values[23],
                        Upc = values.Length > 24 ? values[24] : ""
                    };

                    // Basic validation for critical fields
                    if (string.IsNullOrWhiteSpace(row.TrackNumber))
                    {
                        errorCount++;
                        Log($"ERROR Row {i}: Missing track number");
                        continue;
                    }

                    if (string.IsNullOrWhiteSpace(row.TrackTitle))
                    {
                        errorCount++;
                        Log($"ERROR Row {i}: Missing track title for track #{row.TrackNumber}");
                        continue;
                    }

                    ProcessedInputSheet.Add(row);
                    validRowCount++;
                }
                catch (Exception ex)
                {
                    errorCount++;
                    Log($"ERROR Row {i}: Failed to parse - {ex.Message}");
                }
            }

            // Only log meaningful summary
            if (errorCount > 0)
            {
                Log($"CSV processed: {validRowCount} valid rows, {errorCount} errors");
            }
            else
            {
                Log($"CSV processed successfully: {validRowCount} tracks loaded");
            }

            return validRowCount > 0;
        }

        private void LogColumnMismatch(string[] values, int rowIndex)
        {
            if (values.Length == 0)
            {
                Log($"ERROR Row {rowIndex}: Row is completely empty");
                return;
            }

            // Show which columns are actually missing
            var missingColumns = expectedColumns.Skip(values.Length);

            // Filter out columns that have defaults and aren't critical
            var criticalMissing = missingColumns.Where(col =>
                col != "Social Media Preview Timing" && // Has default
                col != "UPC" // Optional field
            ).Take(5);

            if (criticalMissing.Any())
            {
                string errorMsg = $"ERROR Row {rowIndex}: Missing {criticalMissing.Count()} critical column(s): {string.Join(", ", criticalMissing)}";

                int totalMissing = missingColumns.Count();
                int criticalCount = criticalMissing.Count();

                if (totalMissing > criticalCount)
                {
                    errorMsg += $" (plus {totalMissing - criticalCount} optional columns)";
                }

                Log(errorMsg);
            }
            else
            {
                Log($"ERROR Row {rowIndex}: Missing {25 - values.Length} column(s), but only optional fields");
            }
        }

        // Parse entire CSV content handling multi-line cells properly
        private List<string[]> ParseCSVContent(string content)
        {
            List<string[]> rows = new List<string[]>();
            List<string> currentRow = new List<string>();
            string currentField = "";
            bool inQuotes = false;

            for (int i = 0; i < content.Length; i++)
            {
                char c = content[i];

                if (c == '"')
                {
                    // Handle escaped quotes ("")
                    if (i + 1 < content.Length && content[i + 1] == '"' && inQuotes)
                    {
                        currentField += '"';
                        i++; // Skip the next quote
                    }
                    else
                    {
                        inQuotes = !inQuotes;
                    }
                }
                else if (c == ',' && !inQuotes)
                {
                    currentRow.Add(currentField.Trim());
                    currentField = "";
                }
                else if ((c == '\n' || c == '\r') && !inQuotes)
                {
                    // End of row - add current field and complete the row
                    if (c == '\r' && i + 1 < content.Length && content[i + 1] == '\n')
                    {
                        i++; // Skip the \n in \r\n
                    }

                    currentRow.Add(currentField.Trim());

                    // Only add non-empty rows
                    if (currentRow.Count > 0 && !currentRow.All(field => string.IsNullOrWhiteSpace(field)))
                    {
                        rows.Add(currentRow.ToArray());
                    }

                    currentRow.Clear();
                    currentField = "";
                }
                else
                {
                    currentField += c;
                }
            }

            // Add the last field and row if there's remaining content
            if (!string.IsNullOrEmpty(currentField) || currentRow.Count > 0)
            {
                currentRow.Add(currentField.Trim());
                if (currentRow.Count > 0 && !currentRow.All(field => string.IsNullOrWhiteSpace(field)))
                {
                    rows.Add(currentRow.ToArray());
                }
            }

            return rows;
        }

        // Check if a row is effectively empty (all values are empty or whitespace)
        private bool IsEmptyRow(string[] values)
        {
            if (values == null || values.Length == 0)
                return true;

            foreach (string value in values)
            {
                if (!string.IsNullOrWhiteSpace(value))
                    return false;
            }

            return true;
        }

        // Validate and fix date fields
        private string ValidateAndFixDate(string dateValue, int rowIndex, string fieldName)
        {
            if (string.IsNullOrWhiteSpace(dateValue))
            {
                Log($"WARNING Row {rowIndex}: Empty {fieldName}, leaving blank");
                return "";
            }

            // Try to parse various date formats
            if (DateTime.TryParse(dateValue, out DateTime parsedDate))
            {
                return dateValue; // Keep original format if it parses correctly
            }

            // If parsing fails, use empty field
            Log($"WARNING Row {rowIndex}: Invalid {fieldName} '{dateValue}', leaving blank");
            return "";
        }

        private string ValidateAndFixUnixDate(string unixValue, int rowIndex, string fieldName)
        {
            if (string.IsNullOrWhiteSpace(unixValue))
            {
                Log($"WARNING Row {rowIndex}: Empty {fieldName}, leaving blank");
                return "";
            }

            // Try to parse as unix timestamp
            if (long.TryParse(unixValue, out long timestamp) && timestamp > 0)
            {
                return unixValue; // Valid unix timestamp
            }

            // If parsing fails, use empty field
            Log($"WARNING Row {rowIndex}: Invalid {fieldName} '{unixValue}', leaving blank");
            return "";
        }

        private string ValidateAndFixYear(string yearValue, int rowIndex, string fieldName)
        {
            if (string.IsNullOrWhiteSpace(yearValue))
            {
                Log($"WARNING Row {rowIndex}: Empty {fieldName}, leaving blank");
                return "";
            }

            if (int.TryParse(yearValue, out int year) && year >= 1900 && year <= 2030)
            {
                return yearValue; // Valid year
            }

            // If parsing fails, use empty field
            Log($"WARNING Row {rowIndex}: Invalid {fieldName} '{yearValue}', leaving blank");
            return "";
        }

        private string ValidateAndFixPreviewTime(string timeValue, int rowIndex, string fieldName)
        {
            if (string.IsNullOrWhiteSpace(timeValue))
            {
                return "0"; // Default to 0 seconds
            }

            var parts = timeValue.Split(':');
            if (parts.Length != 2)
            {
                Log($"WARNING Row {rowIndex}: Invalid {fieldName} format '{timeValue}', using default: 0");
                return "0";
            }

            string minutesPart = parts[0].Trim();
            string secondsPart = parts[1].Trim();

            if (!int.TryParse(minutesPart, out int minutes) || !int.TryParse(secondsPart, out int seconds))
            {
                Log($"WARNING Row {rowIndex}: Invalid {fieldName} values '{timeValue}', using default: 0");
                return "0";
            }

            if (minutes < 0 || seconds < 0 || seconds >= 60)
            {
                Log($"WARNING Row {rowIndex}: Invalid {fieldName} range '{timeValue}', using default: 0");
                return "0";
            }

            // Return the validated time as total seconds
            int totalSeconds = (minutes * 60) + seconds;
            return totalSeconds.ToString();
        }

        private void Log(string message)
        {
            LogMessage?.Invoke(message);
        }
    }
}
