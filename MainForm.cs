using System;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace CSVConverter
{
    public partial class MainForm : Form
    {
        private TextBox resultsTextBox = null!;
        private Label instructionLabel = null!;
        private TextBox artistNameTextBox = null!;
        private CheckBox labelInvolvedCheckBox = null!;
        private Button selectOutputButton = null!;
        private Button convertButton = null!;
        private Label artistNameLabel = null!;
        private Label labelInvolvedLabel = null!;
        private Label outputFolderLabel = null!;
        private Label selectedFileLabel = null!;
        private TextBox outputFolderTextBox = null!;
        private Label lyricsLanguageLabel = null!;
        private ComboBox lyricsLanguageComboBox = null!;
        private Label titleLanguageLabel = null!;
        private ComboBox titleLanguageComboBox = null!;
        private Label genreLabel = null!;
        private ComboBox genreComboBox = null!;
        private Label subGenreLabel = null!;
        private ComboBox subGenreComboBox = null!;

        private CSVReader csvReader;
        private OutputCreator outputCreator;
        private ExcelReader excelReader;
        private string? csvFilePath;
        private string outputFolderPath = @"C:\Users\Talof\Desktop\Kamea\Exports";

        private static readonly string[] AvailableLanguages = new string[]
        {
            "ENGLISH", "FRENCH", "DUTCH", "ITALIAN", "PORTUGUESE", "SPANISH",
            "(AFAN) OROMO", "ABKHAZIAN", "AFAR", "AFRIKAANS", "ALBANIAN", "AMHARIC",
            "ARABIC", "ARMENIAN", "ASSAMESE", "AYMARA", "AZERBAIJANI", "BAMBARA",
            "BASHKIR", "BASQUE", "BENGALI, BANGLA", "BHUTANI", "BIHARI", "BISLAMA",
            "BRETON", "BULGARIAN", "BURMESE", "BYELORUSSIAN", "CAMBODIAN", "CATALAN",
            "CHINESE", "CHINESE (SIMPLIFIED)", "CHINESE (TRADITIONAL)", "CORSICAN",
            "CROATIAN", "CZECH", "DANISH", "DUTCH", "ENGLISH", "ESPERANTO",
            "ESTONIAN", "FAROESE", "FIJI", "FINNISH", "FRENCH", "FRISIAN",
            "GALICIAN", "GEORGIAN", "GERMAN", "GREEK", "GREENLANDIC", "GUARANI",
            "GUJARATI", "HAUSA", "HEBREW", "HINDI", "HUNGARIAN", "ICELANDIC",
            "INDONESIAN", "INSTRUMENTAL", "INTERLINGUA", "INTERLINGUE", "INUKTITUT",
            "INUPIAK", "IRISH", "ITALIAN", "JAPANESE", "JAVANESE", "KANNADA",
            "KASHMIRI", "KAZAKH", "KINYARWANDA", "KIRGHIZ", "KIRUNDI", "KOREAN",
            "KURDISH", "LAOTHIAN", "LATIN", "LATVIAN, LETTISH", "LINGALA",
            "LITHUANIAN", "MACEDONIAN", "MALAGASY", "MALAY", "MALAYALAM", "MALTESE",
            "MAORI", "MARATHI", "MOLDAVIAN", "MONGOLIAN", "NAURU", "NEPALI",
            "NORWEGIAN", "OCCITAN", "ORIYA", "PASHTO, PUSHTO", "PERSIAN", "POLISH",
            "PORTUGUESE", "PUNJABI", "QUECHUA", "RHAETO-ROMANCE", "ROMANIAN",
            "RUSSIAN", "SAMOAN", "SANGHO", "SANSKRIT", "SCOTS GAELIC", "SERBIAN",
            "SERBO-CROATIAN", "SESOTHO", "SETSWANA", "SHONA", "SINDHI", "SINHALESE",
            "SISWATI", "SLOVAK", "SLOVENIAN", "SOMALI", "SPANISH", "SUNDANESE",
            "SWAHILI", "SWEDISH", "TAGALOG", "TAJIK", "TAMIL", "TATAR",
            "TELUGU", "THAI", "TIBETAN", "TIGRINYA", "TONGA", "TSONGA",
            "TURKISH", "TURKMEN", "TWI", "UIGHUR", "UKRAINIAN", "URDU",
            "UZBEK", "VIETNAMESE", "VOLAPUK", "WELSH", "WOLOF", "XHOSA",
            "YIDDISH", "YORUBA", "ZHUANG", "ZULU"
        };

        public MainForm()
        {
            csvReader = new CSVReader();
            outputCreator = new OutputCreator();
            excelReader = new ExcelReader();

            csvReader.LogMessage += Log;
            outputCreator.LogMessage += Log;
            excelReader.LogMessage += Log;

            SetupUI();
        }

        private void SetupUI()
        {
            this.Text = "Kame'a CSV Converter";
            this.Size = new Size(900, 700);
            this.AllowDrop = true;
            this.DragEnter += MainForm_DragEnter;
            this.DragDrop += MainForm_DragDrop;
            this.StartPosition = FormStartPosition.CenterScreen;

            // Create a panel for the top section
            var topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 320,
                Padding = new Padding(10)
            };

            // Instruction label
            instructionLabel = new Label
            {
                Text = "Drag and drop Excel (.xlsx) or CSV (.csv) file here\n\n" +
                       "Input: Excel/CSV with 25 columns of track metadata\n" +
                       "Output: Excel file with 2 tabs (Metadata + Contributors)\n\n" +
                       "Configure settings below, then click Convert:",
                Location = new Point(10, 10),
                Size = new Size(860, 100),
                TextAlign = ContentAlignment.TopCenter,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };

            // Selected file label
            selectedFileLabel = new Label
            {
                Text = "No file selected",
                Location = new Point(10, 265),
                Size = new Size(700, 25),
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9),
                ForeColor = Color.Gray
            };

            // Artist name label
            artistNameLabel = new Label
            {
                Text = "Artist Name (English):",
                Location = new Point(10, 120),
                Size = new Size(180, 25),
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 9)
            };

            // Artist name textbox
            artistNameTextBox = new TextBox
            {
                Location = new Point(200, 120),
                Size = new Size(300, 25),
                Font = new Font("Segoe UI", 9)
            };

            // Label involved label
            labelInvolvedLabel = new Label
            {
                Text = "Label Involved:",
                Location = new Point(520, 120),
                Size = new Size(100, 25),
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 9)
            };

            // Label involved checkbox
            labelInvolvedCheckBox = new CheckBox
            {
                Location = new Point(630, 120),
                Size = new Size(25, 25),
                Checked = false
            };

            // Lyrics language label
            lyricsLanguageLabel = new Label
            {
                Text = "Lyrics Language:",
                Location = new Point(10, 170),
                Size = new Size(180, 25),
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 9)
            };

            // Lyrics language combobox
            lyricsLanguageComboBox = new ComboBox
            {
                Location = new Point(200, 170),
                Size = new Size(200, 25),
                Font = new Font("Segoe UI", 9),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            // Add most common lyrics languages first
            lyricsLanguageComboBox.Items.Add("INSTRUMENTAL");
            lyricsLanguageComboBox.Items.Add("HEBREW");
            lyricsLanguageComboBox.Items.Add("ENGLISH");
            lyricsLanguageComboBox.Items.Add("---"); // Separator
            // Add remaining languages
            foreach (var lang in AvailableLanguages)
            {
                if (lang != "INSTRUMENTAL" && lang != "HEBREW" && lang != "ENGLISH")
                    lyricsLanguageComboBox.Items.Add(lang);
            }
            lyricsLanguageComboBox.SelectedIndex = 0; // Default to INSTRUMENTAL
            lyricsLanguageComboBox.SelectedIndexChanged += LyricsLanguage_SelectedIndexChanged;

            // Title language label
            titleLanguageLabel = new Label
            {
                Text = "Title Language:",
                Location = new Point(410, 170),
                Size = new Size(110, 25),
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 9)
            };

            // Title language combobox
            titleLanguageComboBox = new ComboBox
            {
                Location = new Point(530, 170),
                Size = new Size(200, 25),
                Font = new Font("Segoe UI", 9),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            // Add most common title languages first
            titleLanguageComboBox.Items.Add("HEBREW");
            titleLanguageComboBox.Items.Add("ENGLISH");
            titleLanguageComboBox.Items.Add("---"); // Separator
            // Add remaining languages
            foreach (var lang in AvailableLanguages)
            {
                if (lang != "HEBREW" && lang != "ENGLISH")
                    titleLanguageComboBox.Items.Add(lang);
            }
            titleLanguageComboBox.SelectedIndex = 0; // Default to HEBREW
            titleLanguageComboBox.SelectedIndexChanged += TitleLanguage_SelectedIndexChanged;

            // Genre label
            genreLabel = new Label
            {
                Text = "Genre:",
                Location = new Point(10, 200),
                Size = new Size(180, 25),
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 9)
            };

            // Genre combobox
            genreComboBox = new ComboBox
            {
                Location = new Point(200, 200),
                Size = new Size(200, 25),
                Font = new Font("Segoe UI", 9),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            // Add empty option first
            genreComboBox.Items.Add("");
            // Populate genres from GenreData
            var genres = GenreData.GetGenres();
            foreach (var genre in genres)
            {
                genreComboBox.Items.Add(genre);
            }
            if (genreComboBox.Items.Count > 0)
                genreComboBox.SelectedIndex = 0;
            genreComboBox.SelectedIndexChanged += Genre_SelectedIndexChanged;

            // Sub-genre label
            subGenreLabel = new Label
            {
                Text = "Sub Genre:",
                Location = new Point(410, 200),
                Size = new Size(110, 25),
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 9)
            };

            // Sub-genre combobox
            subGenreComboBox = new ComboBox
            {
                Location = new Point(530, 200),
                Size = new Size(200, 25),
                Font = new Font("Segoe UI", 9),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            // Initially populate with empty option (since first genre is empty)
            UpdateSubGenreList("");

            // Output folder label
            outputFolderLabel = new Label
            {
                Text = "Output Folder:",
                Location = new Point(10, 235),
                Size = new Size(180, 25),
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI", 9)
            };

            // Output folder textbox
            outputFolderTextBox = new TextBox
            {
                Location = new Point(200, 235),
                Size = new Size(500, 25),
                Font = new Font("Segoe UI", 9),
                Text = outputFolderPath,
                ReadOnly = true
            };

            // Select output button
            selectOutputButton = new Button
            {
                Text = "Browse...",
                Location = new Point(710, 233),
                Size = new Size(100, 30),
                Font = new Font("Segoe UI", 9)
            };
            selectOutputButton.Click += SelectOutputButton_Click;

            // Convert button
            convertButton = new Button
            {
                Text = "Convert",
                Location = new Point(720, 263),
                Size = new Size(150, 35),
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                BackColor = Color.FromArgb(0, 120, 215),
                ForeColor = Color.White,
                Enabled = false
            };
            convertButton.Click += ConvertButton_Click;

            // Add controls to top panel
            topPanel.Controls.Add(instructionLabel);
            topPanel.Controls.Add(artistNameLabel);
            topPanel.Controls.Add(artistNameTextBox);
            topPanel.Controls.Add(labelInvolvedLabel);
            topPanel.Controls.Add(labelInvolvedCheckBox);
            topPanel.Controls.Add(lyricsLanguageLabel);
            topPanel.Controls.Add(lyricsLanguageComboBox);
            topPanel.Controls.Add(titleLanguageLabel);
            topPanel.Controls.Add(titleLanguageComboBox);
            topPanel.Controls.Add(genreLabel);
            topPanel.Controls.Add(genreComboBox);
            topPanel.Controls.Add(subGenreLabel);
            topPanel.Controls.Add(subGenreComboBox);
            topPanel.Controls.Add(outputFolderLabel);
            topPanel.Controls.Add(outputFolderTextBox);
            topPanel.Controls.Add(selectOutputButton);
            topPanel.Controls.Add(selectedFileLabel);
            topPanel.Controls.Add(convertButton);

            // Results textbox
            resultsTextBox = new TextBox
            {
                Multiline = true,
                Dock = DockStyle.Fill,
                ScrollBars = ScrollBars.Vertical,
                Font = new Font("Consolas", 9),
                ReadOnly = true,
                BackColor = Color.White
            };

            this.Controls.Add(resultsTextBox);
            this.Controls.Add(topPanel);

            Log("=".PadRight(80, '='));
            Log("Kame'a CSV Converter - Ready");
            Log("=".PadRight(80, '='));
            Log("");
            Log("Drag and drop an Excel (.xlsx) or CSV (.csv) file to begin...");
            Log("");
        }

        private void SelectOutputButton_Click(object? sender, EventArgs e)
        {
            using (var folderDialog = new FolderBrowserDialog())
            {
                folderDialog.Description = "Select output folder for CSV files";
                folderDialog.SelectedPath = outputFolderPath;
                folderDialog.ShowNewFolderButton = true;

                if (folderDialog.ShowDialog() == DialogResult.OK)
                {
                    outputFolderPath = folderDialog.SelectedPath;
                    outputFolderTextBox.Text = outputFolderPath;
                    Log($"Output folder changed to: {outputFolderPath}");
                }
            }
        }

        private void ConvertButton_Click(object? sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(csvFilePath))
            {
                Log("ERROR: No file selected. Please drag and drop a file first.");
                return;
            }

            ProcessFile(csvFilePath);
        }

        private void MainForm_DragEnter(object? sender, DragEventArgs e)
        {
            if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
                e.Effect = DragDropEffects.Copy;
        }

        private void MainForm_DragDrop(object? sender, DragEventArgs e)
        {
            if (e.Data == null) return;

            string[]? files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files == null || files.Length == 0) return;

            string filePath = files[0];

            // Check if it's a CSV or Excel file
            bool isCsv = filePath.EndsWith(".csv", StringComparison.OrdinalIgnoreCase);
            bool isExcel = filePath.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase);

            if (!isCsv && !isExcel)
            {
                Log("ERROR: Please drop a CSV (.csv) or Excel (.xlsx) file");
                return;
            }

            // Store the file path and update UI
            csvFilePath = filePath;
            string fileName = Path.GetFileName(filePath);
            selectedFileLabel.Text = $"Selected: {fileName}";
            selectedFileLabel.ForeColor = Color.Black;
            convertButton.Enabled = true;

            Log($"File loaded: {fileName}");
            Log("Configure settings above and click 'Convert' to process.");
            Log("");
        }

        private void ProcessFile(string filePath)
        {
            string fileName = Path.GetFileName(filePath);
            bool isExcel = filePath.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase);

            Log("");
            Log("=".PadRight(80, '='));
            Log($"PROCESSING STARTED: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            Log($"File: {fileName}");
            Log($"Type: {(isExcel ? "Excel (.xlsx)" : "CSV (.csv)")}");
            Log("=".PadRight(80, '='));
            Log("");

            try
            {
                // Validate artist name
                string artistName = artistNameTextBox.Text.Trim();
                if (string.IsNullOrWhiteSpace(artistName))
                {
                    Log("ERROR: Artist name is required. Please enter the artist name in English.");
                    Log("");
                    MessageBox.Show("Please enter the artist name in English before processing the file.",
                        "Artist Name Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    artistNameTextBox.Focus();
                    return;
                }

                // Read the file - convert from Excel if needed
                string csvContent;

                if (isExcel)
                {
                    Log("Step 1: Converting Excel to CSV-UTF8...");
                    csvContent = excelReader.ConvertExcelToCsv(filePath);
                    Log("");
                }
                else
                {
                    Log("Step 1: Reading CSV file...");
                    csvContent = File.ReadAllText(filePath);
                    Log("CSV file loaded");
                    Log("");
                }

                csvReader.SetCSV(csvContent);

                // Parse the CSV
                Log("Step 2: Reading and validating CSV data...");
                bool success = csvReader.ReadCSVFromString();

                if (!success)
                {
                    Log("");
                    Log("✗ Processing failed. Please fix the errors above and try again.");
                    return;
                }

                Log("");
                Log($"Step 3: Processing {csvReader.ProcessedInputSheet.Count} tracks...");

                // Get selected genre and sub-genre
                string genre = genreComboBox.SelectedItem?.ToString() ?? "";
                string subGenre = subGenreComboBox.SelectedItem?.ToString() ?? "";

                // Get lyrics and title languages
                string lyricsLanguage = lyricsLanguageComboBox.SelectedItem?.ToString() ?? "ENGLISH";
                string titleLanguage = titleLanguageComboBox.SelectedItem?.ToString() ?? "ENGLISH";

                // If lyrics language is INSTRUMENTAL, set it to INSTRUMENTAL but keep title language as selected
                if (lyricsLanguage.Equals("INSTRUMENTAL", StringComparison.OrdinalIgnoreCase))
                {
                    lyricsLanguage = "INSTRUMENTAL";
                    // titleLanguage remains as user selected
                }

                // Process output
                outputCreator.ProcessOutputSheet(
                    csvReader.ProcessedInputSheet,
                    artistName,
                    labelInvolvedCheckBox.Checked,
                    genre,
                    subGenre,
                    lyricsLanguage,
                    titleLanguage
                );

                Log($"  - Generated {outputCreator.ProcessedOutputMetadataSheet.Count} metadata rows");
                Log($"  - Generated {outputCreator.ProcessedOutputContributorSheet.Count} contributor entries");
                Log("");

                // Export Excel file with 2 tabs
                Log("Step 4: Exporting Excel file...");
                bool exportSuccess = outputCreator.ExportFiles(outputFolderPath, false, lyricsLanguage, titleLanguage);

                if (exportSuccess)
                {
                    Log("");
                    Log("=".PadRight(80, '='));
                    Log("✓ PROCESSING COMPLETED SUCCESSFULLY");
                    Log("=".PadRight(80, '='));
                    Log("");
                    Log($"Output location: {outputFolderPath}");
                    Log("");

                    // Show success message
                    var result = MessageBox.Show(
                        $"Excel file has been successfully created!\n\n" +
                        $"Location: {outputFolderPath}\n\n" +
                        $"Would you like to open the output folder?",
                        "Success",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Information
                    );

                    if (result == DialogResult.Yes)
                    {
                        System.Diagnostics.Process.Start("explorer.exe", outputFolderPath);
                    }
                }
                else
                {
                    Log("");
                    Log("✗ Export failed. Check error messages above.");
                }
            }
            catch (Exception ex)
            {
                Log("");
                Log($"ERROR: {ex.Message}");
                Log("");
                MessageBox.Show($"An error occurred: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LyricsLanguage_SelectedIndexChanged(object? sender, EventArgs e)
        {
            // Prevent selecting the separator
            if (lyricsLanguageComboBox.SelectedItem?.ToString() == "---")
            {
                lyricsLanguageComboBox.SelectedIndex = 0; // Reset to first item
            }
        }

        private void TitleLanguage_SelectedIndexChanged(object? sender, EventArgs e)
        {
            // Prevent selecting the separator
            if (titleLanguageComboBox.SelectedItem?.ToString() == "---")
            {
                titleLanguageComboBox.SelectedIndex = 0; // Reset to first item
            }
        }

        private void Genre_SelectedIndexChanged(object? sender, EventArgs e)
        {
            string? selectedGenre = genreComboBox.SelectedItem?.ToString();
            UpdateSubGenreList(selectedGenre ?? "");
        }

        private void UpdateSubGenreList(string genre)
        {
            subGenreComboBox.Items.Clear();
            // Always add empty option first
            subGenreComboBox.Items.Add("");

            if (!string.IsNullOrEmpty(genre))
            {
                // Add the genre itself as the first sub-genre option
                subGenreComboBox.Items.Add(genre);

                // Then add all the other sub-genres
                var subGenres = GenreData.GetSubGenres(genre);
                foreach (var subGenre in subGenres)
                {
                    subGenreComboBox.Items.Add(subGenre);
                }
            }

            if (subGenreComboBox.Items.Count > 0)
            {
                subGenreComboBox.SelectedIndex = 0;
            }
        }

        private void Log(string message)
        {
            if (resultsTextBox.InvokeRequired)
            {
                resultsTextBox.Invoke(new Action(() => Log(message)));
            }
            else
            {
                resultsTextBox.AppendText(message + Environment.NewLine);
            }
        }
    }
}
