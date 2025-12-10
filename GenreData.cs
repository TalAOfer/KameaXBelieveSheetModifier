using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;

namespace CSVConverter
{
    /// <summary>
    /// Provides genre and sub-genre data from Believe's template
    /// </summary>
    public static class GenreData
    {
        private const string TEMPLATE_PATH = @"C:\Users\Talof\Desktop\METADATA-NEW-TEMPLATE-EN - Copy - Copy.xlsx";

        private static Dictionary<string, List<string>>? _genreSubgenreMap = null;
        private static List<string>? _genres = null;

        /// <summary>
        /// Gets the list of available genres
        /// </summary>
        public static List<string> GetGenres()
        {
            LoadGenreDataIfNeeded();
            return _genres ?? new List<string>();
        }

        /// <summary>
        /// Gets the list of sub-genres for a given genre
        /// </summary>
        public static List<string> GetSubGenres(string genre)
        {
            LoadGenreDataIfNeeded();

            if (_genreSubgenreMap != null && _genreSubgenreMap.TryGetValue(genre, out var subGenres))
            {
                return subGenres;
            }

            return new List<string>();
        }

        private static void LoadGenreDataIfNeeded()
        {
            if (_genreSubgenreMap != null && _genres != null)
                return;

            try
            {
                LoadGenreDataFromTemplate();
            }
            catch
            {
                // If template loading fails, use hardcoded default values
                LoadDefaultGenreData();
            }
        }

        private static void LoadGenreDataFromTemplate()
        {
            using (var workbook = new XLWorkbook(TEMPLATE_PATH))
            {
                _genreSubgenreMap = new Dictionary<string, List<string>>();
                _genres = new List<string>();

                // First, try to get genres from named range "genres"
                try
                {
                    var genresRange = workbook.NamedRange("genres");
                    if (genresRange != null)
                    {
                        foreach (var cell in genresRange.Ranges.SelectMany(r => r.CellsUsed()))
                        {
                            var value = cell.GetString().Trim();
                            if (!string.IsNullOrEmpty(value) && !_genres.Contains(value))
                            {
                                _genres.Add(value);
                            }
                        }
                    }
                }
                catch
                {
                    // Named range not found, continue with other methods
                }

                // Now extract sub-genres from "newgenres" sheet
                if (_genres.Count > 0)
                {
                    var newgenresSheet = workbook.Worksheet("newgenres");
                    if (newgenresSheet != null)
                    {
                        ExtractSubGenresFromNewGenresSheet(newgenresSheet);
                    }
                }

                // If named range approach didn't work, try other methods
                if (_genres.Count == 0)
                {
                    // Try to find a "Lists" or "Data" sheet with the values
                    var listsSheet = workbook.Worksheets.FirstOrDefault(w =>
                        w.Name.Equals("Lists", StringComparison.OrdinalIgnoreCase) ||
                        w.Name.Equals("Data", StringComparison.OrdinalIgnoreCase) ||
                        w.Name.Equals("Validations", StringComparison.OrdinalIgnoreCase));

                    if (listsSheet != null)
                    {
                        ExtractFromListsSheet(listsSheet);
                    }
                }

                // If not found, try to extract from data validation
                if (_genres.Count == 0)
                {
                    var metadataSheet = workbook.Worksheet("Metadatas");
                    if (metadataSheet != null)
                    {
                        ExtractFromDataValidation(metadataSheet, workbook);
                    }
                }

                // If still nothing found, scan all sheets for genre data
                if (_genres.Count == 0)
                {
                    ExtractFromAllSheets(workbook);
                }

                // If no data validation found, use default
                if (_genres.Count == 0)
                {
                    LoadDefaultGenreData();
                }
            }
        }

        private static void ExtractSubGenresFromNewGenresSheet(IXLWorksheet sheet)
        {
            // Row 1 contains genre names as headers
            // Rows below contain sub-genres for each genre
            var headerRow = sheet.Row(1);

            for (int col = 1; col <= sheet.ColumnsUsed().Count(); col++)
            {
                var genreName = headerRow.Cell(col).GetString().Trim();

                if (string.IsNullOrEmpty(genreName))
                    continue;

                // Check if this genre exists in our _genres list
                if (!_genres.Contains(genreName, StringComparer.OrdinalIgnoreCase))
                    continue;

                // Find the exact match in _genres (to preserve casing)
                var matchedGenre = _genres.FirstOrDefault(g =>
                    g.Equals(genreName, StringComparison.OrdinalIgnoreCase));

                if (matchedGenre == null)
                    continue;

                // Extract sub-genres from this column (starting from row 2)
                var subGenres = new List<string>();
                for (int row = 2; row <= sheet.RowsUsed().Count(); row++)
                {
                    var subGenre = sheet.Cell(row, col).GetString().Trim();
                    if (!string.IsNullOrEmpty(subGenre) && !subGenres.Contains(subGenre))
                    {
                        subGenres.Add(subGenre);
                    }
                }

                if (subGenres.Count > 0)
                {
                    _genreSubgenreMap[matchedGenre] = subGenres;
                }
            }

            // For genres without sub-genres, add a default
            foreach (var genre in _genres)
            {
                if (!_genreSubgenreMap.ContainsKey(genre))
                {
                    _genreSubgenreMap[genre] = new List<string> { "General" };
                }
            }
        }

        private static void ExtractFromListsSheet(IXLWorksheet sheet)
        {
            // Look for columns with "Genre" or "Sub" headers
            var firstRow = sheet.Row(1);
            int genreCol = -1;
            int subGenreCol = -1;

            for (int col = 1; col <= sheet.ColumnsUsed().Count(); col++)
            {
                var header = firstRow.Cell(col).GetString().Trim().ToUpper();
                if (header.Contains("GENRE") && !header.Contains("SUB"))
                {
                    genreCol = col;
                }
                else if (header.Contains("SUB") && header.Contains("GENRE"))
                {
                    subGenreCol = col;
                }
            }

            // Extract genres
            if (genreCol > 0)
            {
                _genres = new List<string>();
                for (int row = 2; row <= sheet.RowsUsed().Count(); row++)
                {
                    var value = sheet.Cell(row, genreCol).GetString().Trim();
                    if (!string.IsNullOrEmpty(value) && !_genres.Contains(value))
                    {
                        _genres.Add(value);
                    }
                }
            }

            // Extract sub-genres (if they're in a separate column)
            if (subGenreCol > 0)
            {
                var allSubGenres = new List<string>();
                for (int row = 2; row <= sheet.RowsUsed().Count(); row++)
                {
                    var value = sheet.Cell(row, subGenreCol).GetString().Trim();
                    if (!string.IsNullOrEmpty(value) && !allSubGenres.Contains(value))
                    {
                        allSubGenres.Add(value);
                    }
                }

                // Map all sub-genres to all genres (since we don't have the mapping)
                foreach (var genre in _genres)
                {
                    _genreSubgenreMap[genre] = new List<string>(allSubGenres);
                }
            }
            else
            {
                // Use default sub-genres for each genre
                foreach (var genre in _genres)
                {
                    _genreSubgenreMap[genre] = GetDefaultSubGenresForGenre(genre);
                }
            }
        }

        private static void ExtractFromDataValidation(IXLWorksheet metadataSheet, XLWorkbook workbook)
        {
            // Genre is in column 10 (J), Sub Genre is in column 11 (K)
            var genreCell = metadataSheet.Cell(3, 10);

            if (genreCell.HasDataValidation)
            {
                var validation = genreCell.GetDataValidation();
                if (validation.AllowedValues == XLAllowedValues.List)
                {
                    var validationFormula = validation.Value;

                    // Check if it's a range reference like "Lists!$A$2:$A$50"
                    if (validationFormula.Contains("!"))
                    {
                        _genres = ExtractFromRangeReference(validationFormula, workbook);
                    }
                    else
                    {
                        // It's a comma-separated list
                        _genres = ParseDataValidationList(validationFormula);
                    }
                }
            }

            // Try to get sub-genres similarly
            if (_genres.Count > 0)
            {
                var subGenreCell = metadataSheet.Cell(3, 11);
                List<string> allSubGenres = new List<string>();

                if (subGenreCell.HasDataValidation)
                {
                    var validation = subGenreCell.GetDataValidation();
                    if (validation.AllowedValues == XLAllowedValues.List)
                    {
                        var validationFormula = validation.Value;

                        if (validationFormula.Contains("!"))
                        {
                            allSubGenres = ExtractFromRangeReference(validationFormula, workbook);
                        }
                        else
                        {
                            allSubGenres = ParseDataValidationList(validationFormula);
                        }
                    }
                }

                // Map sub-genres to genres
                foreach (var genre in _genres)
                {
                    if (allSubGenres.Count > 0)
                    {
                        _genreSubgenreMap[genre] = new List<string>(allSubGenres);
                    }
                    else
                    {
                        _genreSubgenreMap[genre] = GetDefaultSubGenresForGenre(genre);
                    }
                }
            }
        }

        private static void ExtractFromAllSheets(XLWorkbook workbook)
        {
            // Scan all sheets for columns that might contain genre data
            foreach (var sheet in workbook.Worksheets)
            {
                if (sheet.Name.Equals("Metadatas", StringComparison.OrdinalIgnoreCase) ||
                    sheet.Name.Equals("Contributors", StringComparison.OrdinalIgnoreCase))
                    continue;

                ExtractFromListsSheet(sheet);
                if (_genres.Count > 0)
                    break;
            }
        }

        private static List<string> ExtractFromRangeReference(string rangeReference, XLWorkbook workbook)
        {
            var result = new List<string>();

            try
            {
                // Parse range like "Lists!$A$2:$A$50" or "Lists!A2:A50"
                var parts = rangeReference.Split('!');
                if (parts.Length != 2)
                    return result;

                var sheetName = parts[0].Trim('\'', '"');
                var range = parts[1].Replace("$", "");

                var sheet = workbook.Worksheet(sheetName);
                if (sheet == null)
                    return result;

                var cells = sheet.Range(range).CellsUsed();
                foreach (var cell in cells)
                {
                    var value = cell.GetString().Trim();
                    if (!string.IsNullOrEmpty(value) && !result.Contains(value))
                    {
                        result.Add(value);
                    }
                }
            }
            catch
            {
                // If parsing fails, return empty list
            }

            return result;
        }

        private static List<string> ParseDataValidationList(string validationValue)
        {
            // Data validation format: "value1,value2,value3" or range reference
            if (string.IsNullOrEmpty(validationValue))
                return new List<string>();

            // If it's a simple comma-separated list
            if (!validationValue.Contains("!") && !validationValue.Contains("$"))
            {
                return validationValue.Split(',')
                    .Select(s => s.Trim().Trim('"'))
                    .Where(s => !string.IsNullOrEmpty(s))
                    .ToList();
            }

            // If it's a range reference, we'll need to handle it differently
            // For now, return empty and use defaults
            return new List<string>();
        }

        private static void LoadDefaultGenreData()
        {
            // Comprehensive genre/sub-genre mapping based on Believe Digital and industry standards
            _genreSubgenreMap = new Dictionary<string, List<string>>
            {
                { "ALTERNATIVE", new List<string> { "Alternative Rock", "Indie Rock", "Indie Pop", "College Rock", "Grunge", "Britpop", "Gothic Rock", "Emo", "Dream Pop", "Shoegaze" } },
                { "BLUES", new List<string> { "Chicago Blues", "Delta Blues", "Electric Blues", "Contemporary Blues", "Country Blues", "Blues Rock" } },
                { "CHILDREN'S MUSIC", new List<string> { "Lullabies", "Sing-Along", "Stories", "Educational" } },
                { "CHRISTIAN & GOSPEL", new List<string> { "CCM", "Gospel", "Christian Rock", "Christian Pop", "Praise & Worship", "Southern Gospel", "Contemporary Gospel", "Traditional Gospel" } },
                { "CLASSICAL", new List<string> { "Orchestral", "Chamber Music", "Opera", "Symphony", "Concerto", "Sonata", "Baroque", "Romantic", "Modern Classical", "Contemporary Classical" } },
                { "COMEDY", new List<string> { "Standup Comedy", "Novelty", "Parody" } },
                { "COUNTRY", new List<string> { "Contemporary Country", "Traditional Country", "Country Pop", "Outlaw Country", "Bluegrass", "Honky Tonk", "Western Swing", "Americana" } },
                { "DANCE", new List<string> { "Club", "House", "Techno", "Trance", "EDM", "Dubstep", "Drum & Bass", "UK Garage", "Breakbeat", "Electro", "Progressive House", "Deep House", "Tech House" } },
                { "EASY LISTENING", new List<string> { "Lounge", "Bossa Nova", "Exotica", "Space Age Pop", "Instrumental Pop" } },
                { "ELECTRONIC", new List<string> { "Ambient", "IDM", "Downtempo", "Chillout", "Electronica", "Glitch", "Industrial", "Trip Hop", "Synthwave", "Vaporwave" } },
                { "FOLK", new List<string> { "Contemporary Folk", "Traditional Folk", "Singer/Songwriter", "Folk Rock", "Indie Folk", "Americana", "Celtic" } },
                { "HIP-HOP/RAP", new List<string> { "East Coast Rap", "West Coast Rap", "Southern Rap", "Gangsta Rap", "Conscious Rap", "Trap", "Mumble Rap", "Alternative Hip Hop", "Underground Hip Hop", "Boom Bap" } },
                { "HOLIDAY", new List<string> { "Christmas", "Hanukkah", "Halloween", "Thanksgiving", "Easter", "New Year" } },
                { "INDIE", new List<string> { "Indie Rock", "Indie Pop", "Indie Folk", "Indie Electronic", "Lo-Fi" } },
                { "JAZZ", new List<string> { "Smooth Jazz", "Bebop", "Cool Jazz", "Free Jazz", "Fusion", "Latin Jazz", "Swing", "Big Band", "Contemporary Jazz", "Vocal Jazz" } },
                { "LATIN", new List<string> { "Reggaeton", "Salsa", "Bachata", "Merengue", "Cumbia", "Regional Mexican", "Latin Pop", "Mariachi", "Banda", "Norteño", "Tango" } },
                { "METAL", new List<string> { "Heavy Metal", "Thrash Metal", "Death Metal", "Black Metal", "Power Metal", "Progressive Metal", "Doom Metal", "Metalcore", "Nu Metal", "Symphonic Metal" } },
                { "NEW AGE", new List<string> { "Meditation", "Healing", "Nature", "Relaxation", "Ambient" } },
                { "POP", new List<string> { "Pop", "Dance Pop", "Teen Pop", "Electropop", "Synth Pop", "Art Pop", "Indie Pop", "K-Pop", "J-Pop", "Europop" } },
                { "R&B/SOUL", new List<string> { "Contemporary R&B", "Soul", "Neo Soul", "Funk", "Motown", "Quiet Storm", "New Jack Swing" } },
                { "REGGAE", new List<string> { "Roots Reggae", "Dancehall", "Dub", "Ska", "Rocksteady", "Reggae Fusion" } },
                { "ROCK", new List<string> { "Classic Rock", "Hard Rock", "Rock & Roll", "Progressive Rock", "Psychedelic Rock", "Soft Rock", "Arena Rock", "Southern Rock", "Garage Rock", "Surf Rock" } },
                { "SINGER/SONGWRITER", new List<string> { "Contemporary Singer/Songwriter", "Folk Singer/Songwriter", "Pop Singer/Songwriter" } },
                { "SOUNDTRACK", new List<string> { "Film Soundtrack", "TV Soundtrack", "Video Game Soundtrack", "Musical Theater" } },
                { "WORLD", new List<string> { "Afrobeat", "Reggae", "Celtic", "Flamenco", "Klezmer", "Polka", "Middle Eastern", "Indian", "African", "Asian", "Brazilian", "Caribbean" } },
                { "MISC", new List<string> { "Spoken Word", "Poetry", "Audiobook", "Sound Effects", "Field Recordings", "Other" } }
            };

            _genres = _genreSubgenreMap.Keys.OrderBy(k => k).ToList();
        }

        private static List<string> GetDefaultSubGenresForGenre(string genre)
        {
            // Load defaults first if not loaded
            if (_genreSubgenreMap == null)
            {
                LoadDefaultGenreData();
            }

            if (_genreSubgenreMap != null && _genreSubgenreMap.TryGetValue(genre, out var subGenres))
            {
                return subGenres;
            }

            return new List<string> { "General" };
        }
    }
}
