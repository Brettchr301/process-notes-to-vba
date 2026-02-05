# VBATemplates.ps1 - Template definitions and parameter substitution engine
# Templates based on patterns I've seen in actual workbooks at work

function Get-VBATemplates {
    $templates = @(
        # ---- DATA category ----
        @{
            Name        = "CopyRangeToSheet"
            Category    = "Data"
            Description = "Copy a range from one sheet to another"
            Parameters  = @("{SourceSheet}", "{SourceRange}", "{DestSheet}", "{DestCell}")
            Code        = @"
    ' Copy range to another sheet
    Sheets("{SourceSheet}").Range("{SourceRange}").Copy _
        Destination:=Sheets("{DestSheet}").Range("{DestCell}")
"@
        },
        @{
            Name        = "DeleteBlankRows"
            Category    = "Data"
            Description = "Delete rows where a specific column is blank"
            Parameters  = @("{SheetName}", "{ColumnLetter}", "{LastRow}")
            Code        = @"
    ' Delete blank rows in column {ColumnLetter}
    Dim delRow As Long
    With Sheets("{SheetName}")
        For delRow = {LastRow} To 2 Step -1
            If IsEmpty(.Range("{ColumnLetter}" & delRow).Value) Then
                .Rows(delRow).Delete
            End If
        Next delRow
    End With
"@
        },
        @{
            Name        = "ImportCSV"
            Category    = "Data"
            Description = "Import a CSV file into a new worksheet"
            Parameters  = @("{FilePath}", "{SheetName}")
            Code        = @"
    ' Import CSV file
    Dim wb As Workbook
    Set wb = Workbooks.Open("{FilePath}")
    wb.Sheets(1).Copy After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
    ActiveSheet.Name = "{SheetName}"
    wb.Close SaveChanges:=False
"@
        },
        @{
            Name        = "FindAndReplace"
            Category    = "Data"
            Description = "Find and replace values in a range"
            Parameters  = @("{SheetName}", "{Range}", "{FindText}", "{ReplaceText}")
            Code        = @"
    ' Find and replace
    Sheets("{SheetName}").Range("{Range}").Replace _
        What:="{FindText}", _
        Replacement:="{ReplaceText}", _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        MatchCase:=False
"@
        },
        @{
            Name        = "CreateNamedRange"
            Category    = "Data"
            Description = "Define a named range"
            Parameters  = @("{RangeName}", "{SheetName}", "{Range}")
            Code        = @"
    ' Create named range
    ThisWorkbook.Names.Add _
        Name:="{RangeName}", _
        RefersTo:=Sheets("{SheetName}").Range("{Range}")
"@
        },
        @{
            Name        = "DataValidationDropdown"
            Category    = "Data"
            Description = "Add data validation dropdown list to a range"
            Parameters  = @("{SheetName}", "{Range}", "{ListValues}")
            Code        = @"
    ' Add dropdown validation
    With Sheets("{SheetName}").Range("{Range}").Validation
        .Delete
        .Add Type:=xlValidateList, _
            AlertStyle:=xlValidAlertStop, _
            Formula1:="{ListValues}"
        .ShowInput = True
        .ShowError = True
    End With
"@
        },

        # ---- FORMATTING category ----
        @{
            Name        = "BoldHeaderRow"
            Category    = "Formatting"
            Description = "Bold the first row and add bottom border"
            Parameters  = @("{SheetName}", "{Range}")
            Code        = @"
    ' Bold header row with border
    With Sheets("{SheetName}").Range("{Range}")
        .Font.Bold = True
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Interior.Color = RGB(217, 225, 242)
    End With
"@
        },
        @{
            Name        = "ConditionalFormatting"
            Category    = "Formatting"
            Description = "Apply conditional formatting to highlight values"
            Parameters  = @("{SheetName}", "{Range}", "{Operator}", "{Value}", "{Color}")
            Code        = @"
    ' Conditional formatting
    With Sheets("{SheetName}").Range("{Range}")
        .FormatConditions.Delete
        .FormatConditions.Add Type:=xlCellValue, _
            Operator:={Operator}, _
            Formula1:="{Value}"
        .FormatConditions(.FormatConditions.Count).Interior.Color = {Color}
    End With
"@
        },
        @{
            Name        = "FormatAsTable"
            Category    = "Formatting"
            Description = "Convert range to a formatted Excel table"
            Parameters  = @("{SheetName}", "{Range}", "{TableName}")
            Code        = @"
    ' Format range as table
    Dim tbl As ListObject
    Set tbl = Sheets("{SheetName}").ListObjects.Add( _
        xlSrcRange, _
        Sheets("{SheetName}").Range("{Range}"), , xlYes)
    tbl.Name = "{TableName}"
    tbl.TableStyle = "TableStyleMedium9"
"@
        },
        @{
            Name        = "MergeCells"
            Category    = "Formatting"
            Description = "Merge cells in a range and center text"
            Parameters  = @("{SheetName}", "{Range}")
            Code        = @"
    ' Merge and center
    With Sheets("{SheetName}").Range("{Range}")
        .Merge
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
"@
        },
        @{
            Name        = "NumberFormat"
            Category    = "Formatting"
            Description = "Apply number format to a range"
            Parameters  = @("{SheetName}", "{Range}", "{Format}")
            Code        = @"
    ' Apply number format
    Sheets("{SheetName}").Range("{Range}").NumberFormat = "{Format}"
"@
        },

        # ---- CHARTS category (limited - most people just want basic bar/line/pie) ----
        @{
            Name        = "CreateChart"
            Category    = "Charts"
            Description = "Create a chart from data range"
            Parameters  = @("{SheetName}", "{DataRange}", "{ChartType}", "{ChartTitle}")
            Code        = @"
    ' Create chart
    Dim cht As ChartObject
    Set cht = Sheets("{SheetName}").ChartObjects.Add( _
        Left:=300, Top:=50, Width:=450, Height:=300)
    With cht.Chart
        .SetSourceData Source:=Sheets("{SheetName}").Range("{DataRange}")
        .ChartType = {ChartType}
        .HasTitle = True
        .ChartTitle.Text = "{ChartTitle}"
        .HasLegend = True
    End With
"@
        },

        # ---- EMAIL category ----
        @{
            Name        = "SendOutlookEmail"
            Category    = "Email"
            Description = "Send an email via Outlook"
            Parameters  = @("{ToAddress}", "{Subject}", "{Body}")
            Code        = @"
    ' Send email via Outlook
    Dim olApp As Object, olMail As Object
    Set olApp = CreateObject("Outlook.Application")
    Set olMail = olApp.CreateItem(0)
    With olMail
        .To = "{ToAddress}"
        .Subject = "{Subject}"
        .Body = "{Body}"
        .Send
    End With
    Set olMail = Nothing
    Set olApp = Nothing
"@
        },
        @{
            Name        = "SendEmailWithAttachment"
            Category    = "Email"
            Description = "Send email with file attachment"
            Parameters  = @("{ToAddress}", "{Subject}", "{Body}", "{AttachmentPath}")
            Code        = @"
    ' Send email with attachment
    Dim olApp As Object, olMail As Object
    Set olApp = CreateObject("Outlook.Application")
    Set olMail = olApp.CreateItem(0)
    With olMail
        .To = "{ToAddress}"
        .Subject = "{Subject}"
        .Body = "{Body}"
        .Attachments.Add "{AttachmentPath}"
        .Send
    End With
    Set olMail = Nothing
    Set olApp = Nothing
"@
        },

        # ---- FILES category ----
        @{
            Name        = "SaveAsPDF"
            Category    = "Files"
            Description = "Export active sheet or range as PDF"
            Parameters  = @("{FilePath}", "{SheetName}")
            Code        = @"
    ' Save as PDF
    Sheets("{SheetName}").ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:="{FilePath}", _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        OpenAfterPublish:=False
"@
        },
        @{
            Name        = "FileOpenDialog"
            Category    = "Files"
            Description = "Show file open dialog and return path"
            Parameters  = @("{FileFilter}", "{Title}")
            Code        = @"
    ' File open dialog
    Dim filePath As Variant
    filePath = Application.GetOpenFilename( _
        FileFilter:="{FileFilter}", _
        Title:="{Title}")
    If filePath = False Then Exit Sub
"@
        },
        @{
            Name        = "FileSaveDialog"
            Category    = "Files"
            Description = "Show file save dialog"
            Parameters  = @("{FileFilter}", "{Title}", "{DefaultName}")
            Code        = @"
    ' File save dialog
    Dim savePath As Variant
    savePath = Application.GetSaveAsFilename( _
        InitialFileName:="{DefaultName}", _
        FileFilter:="{FileFilter}", _
        Title:="{Title}")
    If savePath = False Then Exit Sub
"@
        },

        # ---- LOOPS category ----
        @{
            Name        = "LoopThroughSheets"
            Category    = "Loops"
            Description = "Loop through all worksheets in the workbook"
            Parameters  = @("{ActionCode}")
            Code        = @"
    ' Loop through all sheets
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        {ActionCode}
    Next ws
"@
        },
        @{
            Name        = "LoopThroughRows"
            Category    = "Loops"
            Description = "Loop through rows in a used range"
            Parameters  = @("{SheetName}", "{StartRow}", "{ColumnLetter}")
            Code        = @"
    ' Loop through rows
    Dim lastRow As Long, i As Long
    lastRow = Sheets("{SheetName}").Cells(Rows.Count, "{ColumnLetter}").End(xlUp).Row
    For i = {StartRow} To lastRow
        ' Process row i
        ' Sheets("{SheetName}").Cells(i, 1).Value
    Next i
"@
        },

        # ---- FILTERS category ----
        @{
            Name        = "AutoFilter"
            Category    = "Filters"
            Description = "Apply AutoFilter to a column"
            Parameters  = @("{SheetName}", "{Range}", "{ColumnNum}", "{Criteria}")
            Code        = @"
    ' Apply auto filter
    With Sheets("{SheetName}")
        If .AutoFilterMode Then .AutoFilterMode = False
        .Range("{Range}").AutoFilter _
            Field:={ColumnNum}, _
            Criteria1:="{Criteria}"
    End With
"@
        },
        @{
            Name        = "SortByColumns"
            Category    = "Filters"
            Description = "Sort data by one or more columns"
            Parameters  = @("{SheetName}", "{DataRange}", "{SortColumn}", "{SortOrder}")
            Code        = @"
    ' Sort data
    With Sheets("{SheetName}").Sort
        .SortFields.Clear
        .SortFields.Add2 _
            Key:=Sheets("{SheetName}").Range("{SortColumn}"), _
            SortOn:=xlSortOnValues, _
            Order:={SortOrder}
        .SetRange Sheets("{SheetName}").Range("{DataRange}")
        .Header = xlYes
        .Apply
    End With
"@
        },

        # ---- FORMULAS category ----
        @{
            Name        = "InsertVLOOKUP"
            Category    = "Formulas"
            Description = "Insert VLOOKUP formula"
            Parameters  = @("{SheetName}", "{Cell}", "{LookupValue}", "{TableRange}", "{ColIndex}")
            Code        = @"
    ' Insert VLOOKUP
    Sheets("{SheetName}").Range("{Cell}").Formula = _
        "=VLOOKUP({LookupValue},{TableRange},{ColIndex},FALSE)"
"@
        },
        @{
            Name        = "InsertINDEXMATCH"
            Category    = "Formulas"
            Description = "Insert INDEX-MATCH formula"
            Parameters  = @("{SheetName}", "{Cell}", "{ReturnRange}", "{LookupRange}", "{LookupValue}")
            Code        = @"
    ' Insert INDEX-MATCH
    Sheets("{SheetName}").Range("{Cell}").Formula = _
        "=INDEX({ReturnRange},MATCH({LookupValue},{LookupRange},0))"
"@
        },
        @{
            Name        = "InsertFormulaAcrossRange"
            Category    = "Formulas"
            Description = "Insert a formula across a range of cells"
            Parameters  = @("{SheetName}", "{Range}", "{Formula}")
            Code        = @"
    ' Insert formula across range
    Sheets("{SheetName}").Range("{Range}").Formula = "{Formula}"
"@
        },
        @{
            Name        = "CreatePivotTable"
            Category    = "Formulas"
            Description = "Create a pivot table from source data"
            Parameters  = @("{SourceSheet}", "{SourceRange}", "{DestSheet}", "{RowField}", "{ValueField}")
            Code        = @"
    ' Create pivot table
    Dim pvtCache As PivotCache
    Dim pvt As PivotTable

    Set pvtCache = ThisWorkbook.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=Sheets("{SourceSheet}").Range("{SourceRange}"))

    Set pvt = pvtCache.CreatePivotTable( _
        TableDestination:=Sheets("{DestSheet}").Range("A3"), _
        TableName:="PivotTable1")

    With pvt
        .PivotFields("{RowField}").Orientation = xlRowField
        .AddDataField .PivotFields("{ValueField}"), _
            "Sum of {ValueField}", xlSum
    End With
"@
        },

        # ---- PROTECTION category ----
        @{
            Name        = "ProtectSheet"
            Category    = "Data"
            Description = "Protect a sheet with optional password"
            Parameters  = @("{SheetName}", "{Password}")
            Code        = @"
    ' Protect sheet
    Sheets("{SheetName}").Protect Password:="{Password}", _
        DrawingObjects:=True, _
        Contents:=True, _
        Scenarios:=True
"@
        },
        @{
            Name        = "UnprotectSheet"
            Category    = "Data"
            Description = "Unprotect a sheet"
            Parameters  = @("{SheetName}", "{Password}")
            Code        = @"
    ' Unprotect sheet
    Sheets("{SheetName}").Unprotect Password:="{Password}"
"@
        }
    )

    return $templates
}

function Get-TemplateByName {
    param([string]$Name)
    $all = Get-VBATemplates
    return $all | Where-Object { $_.Name -eq $Name }
}

function Get-TemplatesByCategory {
    param([string]$Category)
    $all = Get-VBATemplates
    return $all | Where-Object { $_.Category -eq $Category }
}

function Search-Templates {
    param([string]$Query)
    $all = Get-VBATemplates
    $q = $Query.ToLower()
    return $all | Where-Object {
        $_.Name.ToLower().Contains($q) -or
        $_.Description.ToLower().Contains($q) -or
        $_.Category.ToLower().Contains($q)
    }
}

function Invoke-TemplateSubstitution {
    param(
        [hashtable]$Template,
        [hashtable]$Values
    )

    $code = $Template.Code

    foreach ($param in $Template.Parameters) {
        if ($Values.ContainsKey($param)) {
            $code = $code.Replace($param, $Values[$param])
        }
    }

    return $code
}

function Merge-Templates {
    # Chain multiple templates into a single Sub — the bread and butter of this tool
    param(
        [array]$TemplateList,    # array of @{Template=...; Values=...}
        [string]$ProcName = "CombinedProcedure",
        [bool]$ErrorHandling = $true,
        [bool]$ScreenUpdating = $true
    )

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine("Sub ${ProcName}()")

    if ($ErrorHandling) {
        [void]$sb.AppendLine("    On Error GoTo ErrHandler")
    }
    if ($ScreenUpdating) {
        [void]$sb.AppendLine("    Application.ScreenUpdating = False")
    }
    [void]$sb.AppendLine("")

    foreach ($item in $TemplateList) {
        $code = Invoke-TemplateSubstitution -Template $item.Template -Values $item.Values
        [void]$sb.AppendLine($code)
        [void]$sb.AppendLine("")
    }

    if ($ScreenUpdating) {
        [void]$sb.AppendLine("    Application.ScreenUpdating = True")
    }

    if ($ErrorHandling) {
        [void]$sb.AppendLine("    Exit Sub")
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("ErrHandler:")
        [void]$sb.AppendLine("    Application.ScreenUpdating = True")
        [void]$sb.AppendLine("    MsgBox ""Error "" & Err.Number & "": "" & Err.Description, vbCritical")
    }

    [void]$sb.AppendLine("End Sub")

    return $sb.ToString()
}

function Get-AllCategories {
    $all = Get-VBATemplates
    return ($all | ForEach-Object { $_.Category } | Select-Object -Unique | Sort-Object)
}

function Get-TemplateParameterDefaults {
    # Returns sensible defaults for template parameters
    return @{
        "{SheetName}"      = "Sheet1"
        "{SourceSheet}"    = "Sheet1"
        "{DestSheet}"      = "Sheet2"
        "{Range}"          = "A1:Z100"
        "{SourceRange}"    = "A1:Z100"
        "{DataRange}"      = "A1:Z100"
        "{DestCell}"       = "A1"
        "{Cell}"           = "A1"
        "{ColumnLetter}"   = "A"
        "{ColumnNum}"      = "1"
        "{StartRow}"       = "2"
        "{LastRow}"        = "1000"
        "{SortColumn}"     = "A1"
        "{SortOrder}"      = "xlAscending"
        "{ChartType}"      = "xlColumnClustered"
        "{ChartTitle}"     = "Chart"
        "{ToAddress}"      = "user@example.com"
        "{Subject}"        = "Subject"
        "{Body}"           = "Email body here"
        "{FilePath}"       = "C:\Output\file.pdf"
        "{FileFilter}"     = "Excel Files (*.xlsx), *.xlsx"
        "{Title}"          = "Select File"
        "{DefaultName}"    = "output.xlsx"
        "{FindText}"       = "old"
        "{ReplaceText}"    = "new"
        "{Criteria}"       = ">0"
        "{LookupValue}"    = "A2"
        "{TableRange}"     = "Sheet2!A:D"
        "{ColIndex}"       = "2"
        "{ReturnRange}"    = "B:B"
        "{LookupRange}"    = "A:A"
        "{Formula}"        = "=SUM(B2:B100)"
        "{ListValues}"     = "Option1,Option2,Option3"
        "{RangeName}"      = "MyRange"
        "{TableName}"      = "Table1"
        "{Format}"         = "#,##0.00"
        "{Operator}"       = "xlGreater"
        "{Value}"          = "100"
        "{Color}"          = "RGB(255, 199, 206)"
        "{Password}"       = ""
        "{ActionCode}"     = "' Do something with ws"
        "{RowField}"       = "Category"
        "{ValueField}"     = "Amount"
        "{AttachmentPath}" = "C:\Files\report.xlsx"
    }
}
