using System;
using System.Collections.Generic;
using System.IO;
using ClosedXML.Excel;
using static CSVConverter.OutputCreator;

namespace CSVConverter
{
    public class BelieveExporter
    {
        public event Action<string>? LogMessage;

        private const string TEMPLATE_PATH = @"C:\Users\Talof\Desktop\METADATA-NEW-TEMPLATE-EN - Copy - Copy.xlsx";

        /// <summary>
        /// Exports data directly into Believe's template format
        /// </summary>
        public void ExportToBelieveFormat(
            List<OutputMetadataRow> metadataList,
            List<OutputContributorRow> contributorList,
            string outputPath,
            string lyricsLanguage = "ENGLISH",
            string titleLanguage = "ENGLISH")
        {
            try
            {
                Log("Loading Believe template...");

                // Load the Believe template
                using (var workbook = new XLWorkbook(TEMPLATE_PATH))
                {
                    // Fill Metadatas sheet
                    var metadataSheet = workbook.Worksheet("Metadatas");
                    if (metadataSheet == null)
                    {
                        throw new Exception("'Metadatas' worksheet not found in Believe template");
                    }

                    FillMetadataSheet(metadataSheet, metadataList, lyricsLanguage, titleLanguage);
                    Log($"Filled Metadatas sheet with {metadataList.Count} tracks");

                    // Fill Contributors sheet
                    var contributorSheet = workbook.Worksheet("Contributors");
                    if (contributorSheet == null)
                    {
                        throw new Exception("'Contributors' worksheet not found in Believe template");
                    }

                    FillContributorSheet(contributorSheet, contributorList);
                    Log($"Filled Contributors sheet with {contributorList.Count} contributors");

                    // Save the filled template
                    workbook.SaveAs(outputPath);
                    Log($"Believe format exported: {Path.GetFileName(outputPath)}");
                }
            }
            catch (Exception ex)
            {
                Log($"ERROR: Failed to export Believe format - {ex.Message}");
                throw;
            }
        }

        private void FillMetadataSheet(IXLWorksheet sheet, List<OutputMetadataRow> metadataList, string lyricsLanguage, string titleLanguage)
        {
            // Believe format: Row 1 = Release name, Row 2 = Headers, Data starts Row 3
            int startRow = 3;

            // Set release name in A1 (from first track)
            if (metadataList.Count > 0)
            {
                sheet.Cell(1, 1).Value = metadataList[0].releaseTitle;
            }

            // Fill data rows
            for (int i = 0; i < metadataList.Count; i++)
            {
                var row = metadataList[i];
                int rowIndex = startRow + i;

                // Map our data to Believe's 29-column format
                sheet.Cell(rowIndex, 1).Value = row.trackNumber;                          // Track number
                sheet.Cell(rowIndex, 2).Value = row.trackTitle;                           // Track title
                sheet.Cell(rowIndex, 3).Value = row.subtitleOrMixtitleOrVersion;         // Subtitle/Mixtitle/Version
                sheet.Cell(rowIndex, 4).Value = row.cdNumber;                             // CD number
                sheet.Cell(rowIndex, 5).Value = row.releaseTitle;                         // Release title
                sheet.Cell(rowIndex, 6).Value = row.label;                                // Label
                sheet.Cell(rowIndex, 7).Value = row.productionYear;                       // Production year
                sheet.Cell(rowIndex, 8).Value = row.pLine;                                // ℗ line
                sheet.Cell(rowIndex, 9).Value = row.cLine;                                // © line
                sheet.Cell(rowIndex, 10).Value = row.genre;                               // Genre
                sheet.Cell(rowIndex, 11).Value = row.subGenre;                            // Sub Genre
                sheet.Cell(rowIndex, 12).Value = row.trackType;                           // Tracktype
                sheet.Cell(rowIndex, 13).Value = lyricsLanguage;                          // Lyrics language (from user selection)
                sheet.Cell(rowIndex, 14).Value = titleLanguage;                           // Title language (from user selection)
                sheet.Cell(rowIndex, 15).Value = row.parentalAdvisory;                    // Parental advisory
                sheet.Cell(rowIndex, 16).Value = row.territoriesToDeliver;                // Territories to deliver
                sheet.Cell(rowIndex, 17).Value = row.releasePriceTier;                    // Release price tier
                sheet.Cell(rowIndex, 18).Value = row.trackPriceTier;                      // Track price tier
                sheet.Cell(rowIndex, 19).Value = row.digitalReleaseDate;                  // Digital release date
                sheet.Cell(rowIndex, 20).Value = row.originalReleaseDate;                 // Original release date
                sheet.Cell(rowIndex, 21).Value = row.previewStart;                        // Preview start
                sheet.Cell(rowIndex, 22).Value = row.isrcCode;                            // ISRC Code
                // Columns 23-29 are optional and left blank
            }
        }

        private void FillContributorSheet(IXLWorksheet sheet, List<OutputContributorRow> contributorList)
        {
            // Believe format: Row 1 = Headers, Data starts Row 2
            int startRow = 2;

            // Fill data rows
            for (int i = 0; i < contributorList.Count; i++)
            {
                var contributor = contributorList[i];
                int rowIndex = startRow + i;

                // Map our data to Believe's 12-column format
                sheet.Cell(rowIndex, 1).Value = contributor.releaseTitle;              // Release title
                sheet.Cell(rowIndex, 2).Value = contributor.contributorName;           // Contributor Name
                sheet.Cell(rowIndex, 3).Value = contributor.mainArtistOnTracks;        // Main artist on tracks
                sheet.Cell(rowIndex, 4).Value = contributor.featuringOnTracks;         // Featuring on tracks
                sheet.Cell(rowIndex, 5).Value = contributor.composerOnTracks;          // Composer on tracks
                sheet.Cell(rowIndex, 6).Value = contributor.authorOnTracks;            // Author on tracks
                sheet.Cell(rowIndex, 7).Value = contributor.remixerOnTracks;           // Remixer on tracks
                sheet.Cell(rowIndex, 8).Value = contributor.producerOnTracks;          // Producer on tracks
                sheet.Cell(rowIndex, 9).Value = contributor.arrangerOnTracks;          // Arranger on tracks
                // Columns 10-12 (Publisher, Spotify ID, Apple Music ID) are left blank
            }
        }

        private void Log(string message)
        {
            LogMessage?.Invoke(message);
        }
    }
}
