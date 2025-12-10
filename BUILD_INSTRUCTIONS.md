# Build Instructions

## Quick Start

### Run the application immediately:
```bash
cd C:\Users\Talof\Desktop\Kamea\CSVConverter
dotnet run
```

## Building Executables

### Option 1: Simple Build (Requires .NET 7.0 Runtime)
```bash
dotnet build -c Release
```
Executable location: `bin\Release\net7.0-windows\CSVConverter.exe`

### Option 2: Self-Contained (No .NET Runtime Required)
```bash
dotnet publish -c Release -r win-x64 --self-contained -p:PublishSingleFile=true
```
Executable location: `bin\Release\net7.0-windows\win-x64\publish\CSVConverter.exe`

This creates a single .exe file that includes the .NET runtime - perfect for distribution!

### Option 3: Framework-Dependent (Smallest File Size)
```bash
dotnet publish -c Release -r win-x64 --self-contained false -p:PublishSingleFile=true
```
Executable location: `bin\Release\net7.0-windows\win-x64\publish\CSVConverter.exe`

Smaller file size but requires .NET 7.0 Runtime to be installed on target machine.

## Distribution

For distributing to users who may not have .NET installed, use **Option 2** (self-contained).

The single .exe file will be around 60-80MB but requires no installation or dependencies.

## Project Structure

```
CSVConverter/
├── CSVConverter.csproj      # Project file
├── Program.cs               # Entry point
├── MainForm.cs              # Main UI and logic
├── CSVReader.cs             # CSV parsing logic
├── OutputCreator.cs         # CSV generation logic
├── app.manifest             # Windows application settings
├── README.md                # User documentation
└── BUILD_INSTRUCTIONS.md    # This file
```

## Requirements

- .NET 7.0 SDK (for building)
- Windows OS

## Verify Installation

Check if you have .NET 7.0:
```bash
dotnet --list-sdks
```

If you don't have it, download from: https://dotnet.microsoft.com/download/dotnet/7.0
