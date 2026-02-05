# Process Notes to VBA

Turns plain-English process documentation into working VBA macros.

You paste in (or load from a Word doc) something like:

> 1. Open the sales report workbook
> 2. Copy columns A through F from the Data sheet to a new sheet called Summary
> 3. Sort by column D descending
> 4. Bold the header row and add borders
> 5. Delete any rows where column C is blank
> 6. Add a SUM formula at the bottom of column F
> 7. Save as PDF to the Reports folder

...and it generates actual VBA code that does those things.

## What it handles

- Copy/paste ranges between sheets and workbooks
- Formatting: bold, colors, borders, number formats, merge cells
- Sorting and filtering (auto-filter, advanced filter, multi-column sort)
- VLOOKUP, INDEX-MATCH, SUMIF, COUNTIF and other common formulas
- Pivot table creation
- Chart generation
- Sending emails through Outlook
- Save/export as PDF, CSV, or other formats
- Loops (for each sheet, for each row, etc.)
- Conditional logic (if column X is blank, if value > threshold)
- Find and replace
- Data validation
- Insert/delete rows and columns
- Hide/unhide sheets
- Protect/unprotect

## How to use

1. Run `START.vbs` (or launch `powershell -ExecutionPolicy Bypass -File UI.ps1`)
2. Paste your process notes into the left panel, or load a Word doc / text file
3. Click **Generate** - the parser breaks your notes into steps and maps them to VBA operations
4. Review and edit the generated code in the right panel
5. Export as `.bas` file, or copy to clipboard and paste into the VBA editor

## Template library

Bottom panel has 20+ ready-made VBA templates organized by category. Click one to insert it. Templates have placeholder parameters that get filled in based on context.

Categories: Data, Formatting, Charts, Email, Files, Loops, Filters, Formulas

## Generation settings

- Toggle error handling (`On Error GoTo`)
- Toggle `Application.ScreenUpdating` optimization
- Toggle status bar progress display
- Set module name and procedure naming convention

## Requirements

- Windows with PowerShell 5.1+
- .NET Framework (for WPF)
- Microsoft Word (optional - only needed for loading .docx files)

## File structure

```
Core.ps1          - Main logic: parser engine, VBA code generator, Word reader, export
UI.ps1            - WPF interface
NoteParser.ps1    - Text preprocessing, keyword extraction, step-to-action mapping
VBATemplates.ps1  - Template definitions and parameter substitution
config.json       - Settings and keyword mappings
START.vbs         - Launcher
```

## Notes

The generated VBA is meant to be a solid starting point. Complex multi-step processes might need some manual tweaking - the tool gets you 80-90% of the way there and saves a ton of time vs writing everything from scratch.

Output includes comments showing which process step each code block came from, so it's easy to trace back.
