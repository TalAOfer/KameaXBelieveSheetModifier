# Kame'a CSV Converter

A Windows desktop application for converting music metadata from Excel or CSV files into distribution-ready format.

## Features

- **Drag-and-drop support** for both Excel (.xlsx) and CSV (.csv) files
- **Automatic Excel to CSV conversion** with UTF-8 encoding
- Converts one input file (25 columns) into two output CSVs:
  - **Metadata CSV**: Track metadata for distribution
  - **Contributors CSV**: Artist and contributor information
- Real-time validation and error reporting
- Supports Hebrew text (UTF-8 with BOM encoding)
- Configurable artist name and label involvement settings
- Automatic filename sanitization
- Handles multi-line cells in Excel/CSV properly

## Input Format

Expected 25 columns:
1. Track Number
2. Track Classification
3. Input Date
4. Unix Date
5. Track Title
6. Track Length
7. Album Name
8. Artist Name
9. Extra Primary Artist Name
10. Extra Primary Artist Spotify Link
11. Featuring Artist Name
12. Featuring Artist Spotify Link
13. Social Media Preview Timing
14. Producers
15. Authors
16. Composers
17. Arrangers
18. Production Year
19. Master Owner
20. Genre
21. Track Type
22. Lyrical/Instrumental
23. Is Explicit
24. ISRC
25. UPC

## Requirements

- .NET 7.0 Runtime or SDK
- Windows operating system

## Running the Application

### Option 1: Run from source

```bash
cd CSVConverter
dotnet run
```

### Option 2: Build and run executable

```bash
dotnet build -c Release
cd bin\Release\net7.0-windows
CSVConverter.exe
```

### Option 3: Create standalone executable

```bash
dotnet publish -c Release -r win-x64 --self-contained
```

The self-contained executable will be in `bin\Release\net7.0-windows\win-x64\publish\`

## Usage

1. Launch the application
2. Enter the **Artist Name** in English (required)
3. Check **Label Involved** if applicable
4. Optionally change the output folder using the **Browse** button
5. Drag and drop your **Excel (.xlsx) or CSV (.csv)** file onto the window
   - Excel files are automatically converted to CSV-UTF8 format
   - No need to manually convert Excel to CSV anymore!
6. Review the processing log
7. The two output CSV files will be created in the output folder

## Output Files

The application creates two CSV files with names based on the album/release title:

- `[ReleaseName]_Metadata.csv` - Track metadata for distribution
- `[ReleaseName]_Contributors.csv` - Contributor information with track assignments

## Default Output Location

`C:\Users\Talof\Desktop\Kamea\Exports`

You can change this using the Browse button in the application.

## Error Handling

The application validates:
- Required fields (Track Number, Track Title)
- Date formats
- Unix timestamps
- Production years (1900-2030)
- Preview timing format (MM:SS)
- Column count

Warnings and errors are displayed in the log area. The application will continue processing valid rows even if some rows have errors.

## Technology

- .NET 7.0
- Windows Forms
- C# 11

## Notes

- Files with Hebrew text are exported with UTF-8 BOM encoding
- Empty rows in the CSV are automatically skipped
- Multi-line cells are properly handled
- The application will detect if output files are open in Excel and warn you
