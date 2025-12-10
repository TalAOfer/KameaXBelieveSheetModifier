using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using static CSVConverter.CSVReader;

namespace CSVConverter
{
    public class OutputCreator
    {
        public List<OutputMetadataRow> ProcessedOutputMetadataSheet { get; private set; } = new();
        public List<OutputContributorRow> ProcessedOutputContributorSheet { get; private set; } = new();
        public event Action<string>? LogMessage;

        private static readonly Dictionary<string, int> HebrewMonths = new(StringComparer.OrdinalIgnoreCase)
        {
            { "ינואר", 1 },
            { "פברואר", 2 },
            { "מרץ", 3 },
            { "אפריל", 4 },
            { "מאי", 5 },
            { "יוני", 6 },
            { "יולי", 7 },
            { "אוגוסט", 8 },
            { "ספטמבר", 9 },
            { "אוקטובר", 10 },
            { "נובמבר", 11 },
            { "דצמבר", 12 }
        };

        public class OutputMetadataRow
        {
            public string trackNumber = string.Empty;
            public string trackTitle = string.Empty;
            public string subtitleOrMixtitleOrVersion = string.Empty;
            public string cdNumber = string.Empty;
            public string releaseTitle = string.Empty;
            public string label = string.Empty;
            public string productionYear = string.Empty;
            public string pLine = string.Empty;
            public string cLine = string.Empty;
            public string genre = string.Empty;
            public string subGenre = string.Empty;
            public string trackType = string.Empty;
            public string lyricsLanguage = string.Empty;
            public string titleLanguage = string.Empty;
            public string parentalAdvisory = string.Empty;
            public string territoriesToDeliver = string.Empty;
            public string releasePriceTier = string.Empty;
            public string trackPriceTier = string.Empty;
            public string digitalReleaseDate = string.Empty;
            public string originalReleaseDate = string.Empty;
            public string previewStart = string.Empty;
            public string isrcCode = string.Empty;
        }

        public class OutputContributorRow
        {
            public string releaseTitle = string.Empty;
            public string contributorName = string.Empty;
            public string mainArtistOnTracks = string.Empty;
            public string featuringOnTracks = string.Empty;
            public string composerOnTracks = string.Empty;
            public string authorOnTracks = string.Empty;
            public string remixerOnTracks = string.Empty;
            public string producerOnTracks = string.Empty;
            public string arrangerOnTracks = string.Empty;
        }

        private class TrackContributors
        {
            public List<string> MainArtists { get; set; } = new();
            public List<string> FeaturingArtists { get; set; } = new();
            public List<string> Composers { get; set; } = new();
            public List<string> Authors { get; set; } = new();
            public List<string> Producers { get; set; } = new();
            public List<string> Arrangers { get; set; } = new();
        }

        public void ProcessOutputSheet(List<InputRow> processedInputSheet, string artistNameInEnglish, bool isLabelInvolved, string genre = "", string subGenre = "", string lyricsLanguage = "ENGLISH", string titleLanguage = "ENGLISH")
        {
            ProcessedOutputMetadataSheet.Clear();

            int trackCount = processedInputSheet.Count;
            string releasePriceTier = GetReleasePriceTier(trackCount);
            string trackPriceTier = "SINGLE2 - (0,99€ / 0,99$)";

            foreach (InputRow inputRow in processedInputSheet)
            {
                OutputMetadataRow outputMetadataRow = GetOutputMetadataFromInput(
                    inputRow,
                    artistNameInEnglish,
                    isLabelInvolved,
                    genre,
                    subGenre,
                    releasePriceTier,
                    trackPriceTier,
                    lyricsLanguage,
                    titleLanguage
                );
                ProcessedOutputMetadataSheet.Add(outputMetadataRow);
            }

            GetOutputContributorFromInput(processedInputSheet);
        }

        private string GetReleasePriceTier(int trackCount)
        {
            if (trackCount == 1)
                return "DIGITAL45 - (1,49€ / 1,99$)";
            else if (trackCount > 1 && trackCount <= 5)
                return "EP - (2,99€ / 3,99$)";
            else // trackCount > 5
                return "MIDLINE - (8,99€ / 9,99$)";
        }

        public bool ExportFiles(string folderPath, bool useBelieveFormat = false, string lyricsLanguage = "ENGLISH", string titleLanguage = "ENGLISH")
        {
            try
            {
                if (!Directory.Exists(folderPath))
                    Directory.CreateDirectory(folderPath);

                string releaseName = GetSanitizedReleaseName();

                // Export Excel file with 2 tabs (Metadata and Contributors)
                return ExportExcel(folderPath, releaseName);
            }
            catch (Exception ex)
            {
                Log($"ERROR: Failed to export files - {ex.Message}");
                return false;
            }
        }

        public bool ExportBelieveFormat(string folderPath, string? releaseName = null, string lyricsLanguage = "ENGLISH", string titleLanguage = "ENGLISH")
        {
            try
            {
                releaseName ??= GetSanitizedReleaseName();
                string outputPath = Path.Combine(folderPath, $"{releaseName}_Believe.xlsx");

                var believeExporter = new BelieveExporter();
                believeExporter.LogMessage += Log;

                believeExporter.ExportToBelieveFormat(
                    ProcessedOutputMetadataSheet,
                    ProcessedOutputContributorSheet,
                    outputPath,
                    lyricsLanguage,
                    titleLanguage
                );

                Log($"Believe format file exported: {Path.GetFileName(outputPath)}");
                return true;
            }
            catch (Exception ex)
            {
                Log($"ERROR: Failed to export Believe format - {ex.Message}");
                return false;
            }
        }

        public bool ExportCSVs(string folderPath)
        {
            return ExportCSVs(folderPath, GetSanitizedReleaseName());
        }

        private bool ExportCSVs(string folderPath, string releaseName)
        {
            try
            {
                string metadataCSV = GenerateMetadataCSV();
                string contributorsCSV = GenerateContributorsCSV();

                var utf8WithBOM = new UTF8Encoding(true);

                string metadataPath = Path.Combine(folderPath, $"{releaseName}_Metadata.csv");
                string contributorsPath = Path.Combine(folderPath, $"{releaseName}_Contributors.csv");

                WriteFileWithLockCheck(metadataPath, metadataCSV, utf8WithBOM);
                WriteFileWithLockCheck(contributorsPath, contributorsCSV, utf8WithBOM);

                Log($"CSV files exported:");
                Log($"  - {Path.GetFileName(metadataPath)}");
                Log($"  - {Path.GetFileName(contributorsPath)}");
                return true;
            }
            catch (Exception ex)
            {
                Log($"ERROR: Failed to export CSV files - {ex.Message}");
                return false;
            }
        }

        public bool ExportExcel(string folderPath, string? releaseName = null)
        {
            try
            {
                releaseName ??= GetSanitizedReleaseName();

                string excelPath = Path.Combine(folderPath, $"{releaseName}.xlsx");

                var excelWriter = new ExcelWriter();
                excelWriter.LogMessage += Log;

                excelWriter.ExportToExcel(
                    ProcessedOutputMetadataSheet,
                    ProcessedOutputContributorSheet,
                    excelPath,
                    "Metadata",
                    "Contributors"
                );

                Log($"Excel file exported: {Path.GetFileName(excelPath)}");
                return true;
            }
            catch (Exception ex)
            {
                Log($"ERROR: Failed to export Excel file - {ex.Message}");
                return false;
            }
        }

        private string GetSanitizedReleaseName()
        {
            string releaseName = "Release";
            if (ProcessedOutputMetadataSheet.Count > 0)
            {
                releaseName = ProcessedOutputMetadataSheet[0].releaseTitle;

                // Sanitize the release name to create a valid filename
                foreach (char c in Path.GetInvalidFileNameChars())
                {
                    releaseName = releaseName.Replace(c, '_');
                }

                // Trim and ensure it's not empty
                releaseName = releaseName.Trim();
                if (string.IsNullOrEmpty(releaseName))
                    releaseName = "Release";

                // Truncate if too long to prevent path issues
                if (releaseName.Length > 50)
                    releaseName = releaseName.Substring(0, 50);
            }

            return releaseName;
        }

        private void WriteFileWithLockCheck(string filePath, string content, Encoding encoding)
        {
            try
            {
                File.WriteAllText(filePath, content, encoding);
            }
            catch (UnauthorizedAccessException)
            {
                string fileName = Path.GetFileName(filePath);
                throw new Exception($"File '{fileName}' is open in another program (Excel/editor). Please close it and try again.");
            }
            catch (IOException ex)
            {
                string fileName = Path.GetFileName(filePath);
                if (ex.Message.Contains("being used by another process") ||
                    ex.Message.Contains("file is being used") ||
                    ex.HResult == -2147024864) // File in use error code
                {
                    throw new Exception($"File '{fileName}' is open in another program. Please close it and try again.");
                }
                throw new Exception($"Cannot write to '{fileName}': {ex.Message}");
            }
        }

        private OutputMetadataRow GetOutputMetadataFromInput(
            InputRow inputRow,
            string artistNameInEnglish,
            bool isLabelInvolved,
            string genre = "",
            string subGenre = "",
            string releasePriceTier = "",
            string trackPriceTier = "",
            string lyricsLanguage = "ENGLISH",
            string titleLanguage = "ENGLISH")
        {
            OutputMetadataRow outputMetadataRow = new OutputMetadataRow
            {
                trackNumber = inputRow.TrackNumber,
                trackTitle = inputRow.TrackTitle,
                subtitleOrMixtitleOrVersion = "",
                cdNumber = "1",
                releaseTitle = inputRow.AlbumName,
                label = "Kame'a",
                productionYear = inputRow.ProductionYear,
                pLine = GetPLine(artistNameInEnglish, isLabelInvolved),
                cLine = artistNameInEnglish,
                genre = genre,
                subGenre = subGenre,
                trackType = GetTrackType(inputRow.TrackType),
                lyricsLanguage = lyricsLanguage,
                titleLanguage = titleLanguage,
                parentalAdvisory = inputRow.IsExplicit.ToUpper(),
                territoriesToDeliver = "WORLD",
                releasePriceTier = releasePriceTier,
                trackPriceTier = trackPriceTier,
                digitalReleaseDate = inputRow.UnixDate,
                originalReleaseDate = inputRow.UnixDate,
                previewStart = inputRow.SocialMediaPreviewTiming,
                isrcCode = inputRow.Isrc
            };

            return outputMetadataRow;
        }

        private string GetPLine(string artistNameInEnglish, bool isLabelInvolved)
        {
            if (!isLabelInvolved)
            {
                return artistNameInEnglish + " under exclusive license to Kame'a - Independent Music Group";
            }
            else
            {
                return artistNameInEnglish + " & Kame'a - Independent Music Group";
            }
        }

        private string GetTrackType(string inputTrackType)
        {
            return inputTrackType switch
            {
                "מקור" => "ORIGINAL",
                "בהופעה חיה" => "ORIGINAL",
                "קאבר" => "COVER",
                "רמיקס" => "ORIGINAL",
                _ => "ORIGINAL"
            };
        }

        private void GetOutputContributorFromInput(List<InputRow> processedInputSheet)
        {
            ProcessedOutputContributorSheet.Clear();

            // Get release title from the first track (all tracks should have the same album name)
            string releaseTitle = processedInputSheet.Count > 0 ? processedInputSheet[0].AlbumName : "";

            foreach (InputRow inputRow in processedInputSheet)
            {
                string trackNumber = inputRow.TrackNumber;

                TrackContributors trackContributors = new()
                {
                    MainArtists = GetPrimaryArtists(inputRow),
                    FeaturingArtists = ParseContributors(inputRow.FeaturingArtist_Name),
                    Composers = ParseContributors(inputRow.Composers),
                    Authors = ParseContributors(inputRow.Authors),
                    Producers = ParseContributors(inputRow.Producers),
                    Arrangers = ParseContributors(inputRow.Arrangers)
                };

                // Loop through all contributor types
                AddContributorsToList(trackContributors.MainArtists, trackNumber, releaseTitle, "mainArtistOnTracks");
                AddContributorsToList(trackContributors.FeaturingArtists, trackNumber, releaseTitle, "featuringOnTracks");
                AddContributorsToList(trackContributors.Composers, trackNumber, releaseTitle, "composerOnTracks");
                AddContributorsToList(trackContributors.Authors, trackNumber, releaseTitle, "authorOnTracks");
                AddContributorsToList(trackContributors.Producers, trackNumber, releaseTitle, "producerOnTracks");
                AddContributorsToList(trackContributors.Arrangers, trackNumber, releaseTitle, "arrangerOnTracks");
            }
        }

        private void AddContributorsToList(List<string> contributors, string trackNumber, string releaseTitle, string roleField)
        {
            string cdNumber = "1"; // default CD number

            if (!int.TryParse(trackNumber, out int parsedTrackNumber))
            {
                Log($"WARNING: Invalid track number '{trackNumber}', skipping contributors");
                return;
            }

            string formattedTrack = $"{cdNumber}.{parsedTrackNumber}";

            foreach (string contributor in contributors)
            {
                var existing = ProcessedOutputContributorSheet
                    .Find(row => row.contributorName == contributor);

                if (existing == null)
                {
                    existing = new OutputContributorRow
                    {
                        contributorName = contributor,
                        releaseTitle = releaseTitle,
                        mainArtistOnTracks = "",
                        featuringOnTracks = "",
                        composerOnTracks = "",
                        authorOnTracks = "",
                        remixerOnTracks = "",
                        producerOnTracks = "",
                        arrangerOnTracks = ""
                    };
                    ProcessedOutputContributorSheet.Add(existing);
                }

                var field = typeof(OutputContributorRow).GetField(roleField);
                if (field != null)
                {
                    string currentValue = field.GetValue(existing) as string ?? "";
                    List<string> trackNumbers = new(currentValue.Split(';', StringSplitOptions.RemoveEmptyEntries));

                    if (!trackNumbers.Contains(formattedTrack))
                    {
                        trackNumbers.Add(formattedTrack);
                        field.SetValue(existing, string.Join(";", trackNumbers));
                    }
                }
                else
                {
                    Log($"ERROR: Unknown contributor role field: {roleField}");
                }
            }
        }

        public static List<string> ParseContributors(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return new List<string>();

            // Replace " ו" (space and vav) with comma for "and" separator
            string normalized = input.Replace(" ו", ",");

            var rawParts = normalized.Split(',', StringSplitOptions.RemoveEmptyEntries);

            List<string> contributors = new();
            foreach (var part in rawParts)
            {
                string name = part.Trim();
                if (!string.IsNullOrEmpty(name))
                    contributors.Add(name);
            }

            return contributors;
        }

        private List<string> GetPrimaryArtists(InputRow inputRow)
        {
            List<string> primaryArtists = new()
            {
                inputRow.ArtistName
            };

            // Parse and add extra primary artists
            List<string> extraPrimaryArtists = ParseContributors(inputRow.ExtraPrimaryArtist_Name);
            foreach (string artist in extraPrimaryArtists)
            {
                if (!string.IsNullOrWhiteSpace(artist))
                    primaryArtists.Add(artist);
            }

            return primaryArtists;
        }

        private string GenerateCSVFromList<T>(List<T> dataList)
        {
            if (dataList == null || dataList.Count == 0)
                return string.Empty;

            var csv = new StringBuilder();
            var type = typeof(T);
            var fields = type.GetFields();

            // Header
            string header = string.Join(",", Array.ConvertAll(fields, f => f.Name));
            csv.AppendLine(header);

            // Rows
            foreach (var item in dataList)
            {
                List<string> values = new();
                foreach (var field in fields)
                {
                    var rawValue = field.GetValue(item);
                    string value = rawValue != null ? rawValue.ToString() ?? "" : "";

                    // Escape quotes and commas
                    value = value.Replace("\"", "\"\"");
                    if (value.Contains(",") || value.Contains("\"") || value.Contains("\n"))
                        value = $"\"{value}\"";

                    values.Add(value);
                }
                csv.AppendLine(string.Join(",", values));
            }

            return csv.ToString();
        }

        public string GenerateMetadataCSV()
        {
            return GenerateCSVFromList(ProcessedOutputMetadataSheet);
        }

        public string GenerateContributorsCSV()
        {
            return GenerateCSVFromList(ProcessedOutputContributorSheet);
        }

        private void Log(string message)
        {
            LogMessage?.Invoke(message);
        }
    }
}
