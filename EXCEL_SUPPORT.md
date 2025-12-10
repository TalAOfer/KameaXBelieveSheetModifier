# Excel Support

## New Feature: Direct Excel File Processing

The CSV Converter now accepts Excel files (.xlsx) directly! No more manual conversion to CSV-UTF8.

## How It Works

### Before (Manual Process):
1. Open Excel file
2. Save As → CSV UTF-8
3. Drag CSV into converter
4. Process

### Now (Automated):
1. Drag Excel file (.xlsx) into converter
2. Process (automatic conversion happens internally)

## What Happens Internally

When you drop an .xlsx file:

1. **Excel Reading**: Uses ClosedXML library to read the Excel file
2. **Data Type Detection**: Automatically handles:
   - Numbers (preserves whole numbers vs decimals)
   - Dates (converts to standard format)
   - Text (preserves Hebrew and special characters)
   - Boolean values
3. **CSV Conversion**: Converts to proper CSV format with:
   - Proper quote escaping
   - Comma and newline handling
   - UTF-8 encoding with BOM (for Hebrew support)
4. **Processing**: The CSV is then processed normally

## Supported Excel Features

✓ **Multiple data types** (text, numbers, dates)
✓ **Hebrew text** (fully preserved)
✓ **Multi-line cells** (properly escaped)
✓ **Empty cells** (handled correctly)
✓ **Special characters** (commas, quotes, etc.)
✓ **Date formats** (automatically converted)

## Not Supported

✗ **Multiple worksheets** (only first worksheet is processed)
✗ **Formulas** (only the calculated values are used)
✗ **Formatting** (colors, fonts, etc. - only data is extracted)
✗ **Charts/Images** (ignored)
✗ **.xls files** (only .xlsx format - old Excel format not supported)

## Benefits

- **Time Saving**: No manual CSV conversion needed
- **Error Prevention**: Eliminates encoding issues from manual saves
- **Convenience**: Direct workflow from Excel to output CSVs
- **Hebrew Support**: Proper UTF-8 BOM encoding automatically applied

## Technical Details

### Library Used
- **ClosedXML** v0.102.2 (MIT License)
- Open-source, well-maintained library
- Specifically designed for .xlsx files

### Excel Reading Process
```csharp
// Reads first worksheet
var worksheet = workbook.Worksheet(1);

// Gets only used range (ignores empty rows/columns)
var range = worksheet.RangeUsed();

// Processes each cell with proper type detection
foreach (var cell in range)
{
    // Handles: DateTime, Number, Boolean, Text
    // Escapes: Quotes, Commas, Newlines
}
```

### File Size Considerations
- The ClosedXML library adds ~2-3MB to the application
- Minimal impact on performance
- Files with thousands of rows process in seconds

## Troubleshooting

### "Failed to read Excel file"
- Make sure file is a valid .xlsx file
- Close Excel if the file is open
- Check if file is corrupted

### "Worksheet is empty"
- Excel file has no data
- Data might be on a different worksheet (only first sheet is read)

### "Unexpected column count"
- Excel has extra columns or missing columns
- Check if your Excel structure matches the expected 25 columns

## Example

**Your Excel File:**
```
Column A: 1
Column B: מקור
Column C: 01/01/2025
...
```

**Automatically Converts To:**
```csv
"1","מקור","2025-01-01 00:00:00",...
```

**Then Processes Normally** → Creates Metadata.csv + Contributors.csv
