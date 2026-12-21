# Building simpleOffice

## Requirements

- Windows 10 (2004) or later
- [.NET SDK 10](https://dotnet.microsoft.com/download) or later
- [Inno Setup 6/7](https://jrsoftware.org/isinfo.php) (only for the installer)

## Run and test

```powershell
# Run in debug mode
dotnet run --project src\SimpleSheet.App
dotnet run --project src\SimpleDocs.App

# Tests
dotnet test tests\SimpleSheet.Tests
dotnet test tests\SimpleDocs.Tests
```

## Build everything

```powershell
.\build.ps1
```

Runs the tests, publishes both apps to `artifacts\publish` and creates the installer in `artifacts\installer`.

| Option | Effect |
|---|---|
| `-SkipTests` | Don't run the tests |
| `-SkipInstaller` | Only publish the apps |
| `-Configuration <name>` | Build configuration (default `Release`) |

### How the installer is assembled

All apps install into one folder and share the .NET and Windows App SDK runtime.
`build.ps1` publishes each app separately, then splits the files:

- Files identical in every app are always installed.
- Files specific to one app are installed only if that app is selected.
- If the same file has different content in two apps, the build stops.

## Project layout

```
src/
  SimpleOffice.Common/   Shared app code (window, dialogs, file pickers)
  SimpleSheet.Core/      Sheet model, values, formats, formula engine
  SimpleSheet.IO/        CSV and XLSX reading/writing
  SimpleSheet.App/       WinUI 3 app (window and grid)
  SimpleDocs.Core/       Document model; DOCX, ODT and DOC formats
  SimpleDocs.App/        WinUI 3 app (document editor)
tests/                   xUnit tests for simpleSheet and simpleDocs
installer/               Inno Setup script
tools/make-icons.ps1     Generates the icons
samples/                 Example files
build.ps1                Tests + publish + installer
```

## Technology

- C# / .NET 10 and WinUI 3 (Windows App SDK, self-contained).
- Win2D draws the spreadsheet grid; WinUI `RichEditBox` is the document editor.
- ClosedXML for XLSX (Excel is not needed).
- Own CSV reader, formula engine, and DOCX/ODT/DOC readers and writers (no extra dependencies).
- Inno Setup for the installer.
