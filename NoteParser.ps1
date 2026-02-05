# NoteParser.ps1 - Text preprocessing, keyword extraction, step-to-action mapping

function Initialize-ParserConfig {
    $scriptDir = Split-Path -Parent $MyInvocation.ScriptName
    if (-not $scriptDir) { $scriptDir = $PSScriptRoot }
    $configPath = Join-Path $scriptDir "config.json"
    if (Test-Path $configPath) {
        return (Get-Content $configPath -Raw | ConvertFrom-Json)
    }
    return $null
}

function Split-IntoSteps {
    # Break raw text into individual process steps
    param([string]$RawText)

    if ([string]::IsNullOrWhiteSpace($RawText)) {
        return @()
    }

    # Normalize line endings
    $text = $RawText -replace "`r`n", "`n"
    $text = $text -replace "`r", "`n"

    # Trim leading/trailing whitespace
    $text = $text.Trim()

    $steps = @()

    # Try numbered steps first: "1." or "1)" or "Step 1:" or "Step 1 -"
    # This regex handles most cases but might miss Roman numerals (i, ii, iii) or lettered steps (a, b, c)
    $numberedPattern = '(?m)^[\s]*(?:step\s*)?(\d+)[\.\)\:\-]\s*(.+?)(?=\n[\s]*(?:step\s*)?\d+[\.\)\:\-]|\z)'
    $numberedMatches = [regex]::Matches($text, $numberedPattern, 'IgnoreCase,Singleline')

    if ($numberedMatches.Count -ge 2) {
        foreach ($m in $numberedMatches) {
            $stepNum = [int]$m.Groups[1].Value
            $stepText = $m.Groups[2].Value.Trim()
            # Clean up multi-line step text
            $stepText = $stepText -replace '\n\s+', ' '
            $stepText = $stepText.Trim()
            if ($stepText.Length -gt 0) {
                $steps += @{
                    Number = $stepNum
                    Text   = $stepText
                    Raw    = $m.Value.Trim()
                }
            }
        }
        return $steps
    }

    # Try bullet points: "- " or "* " or ">> "
    $bulletPattern = '(?m)^[\s]*[\-\*\>]+\s+(.+)'
    $bulletMatches = [regex]::Matches($text, $bulletPattern)

    if ($bulletMatches.Count -ge 2) {
        $num = 1
        foreach ($m in $bulletMatches) {
            $stepText = $m.Groups[1].Value.Trim()
            if ($stepText.Length -gt 0) {
                $steps += @{
                    Number = $num
                    Text   = $stepText
                    Raw    = $m.Value.Trim()
                }
                $num++
            }
        }
        return $steps
    }

    # Fall back to splitting on sentences / line breaks
    $lines = $text -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -gt 0 }
    $num = 1
    foreach ($line in $lines) {
        # If a line has multiple sentences, split on period followed by uppercase
        $sentences = $line -split '(?<=\.)\s+(?=[A-Z])'
        foreach ($s in $sentences) {
            $clean = $s.Trim().TrimEnd('.')
            if ($clean.Length -gt 3) {
                $steps += @{
                    Number = $num
                    Text   = $clean
                    Raw    = $s.Trim()
                }
                $num++
            }
        }
    }

    return $steps
}

function Find-ActionKeywords {
    # Extract action keywords from a step's text
    param([string]$StepText)

    $actions = @{
        "copy"      = @("copy", "duplicate", "replicate", "transfer")
        "paste"     = @("paste", "place", "put into", "move to")
        "format"    = @("format", "style", "bold", "italic", "underline", "color", "highlight", "font", "border")
        "filter"    = @("filter", "show only", "autofilter", "hide rows where")
        "sort"      = @("sort", "order by", "arrange by", "rank by", "ascending", "descending")
        "email"     = @("email", "send email", "send mail", "outlook", "notify via email", "e-mail")
        "save"      = @("save as", "save to", "export as", "export to", "write to file", "output to")
        "calculate" = @("calculate", "sum", "total", "average", "count", "add up", "compute", "subtotal")
        "lookup"    = @("vlookup", "index match", "index/match", "lookup", "cross-reference", "xlookup", "hlookup")
        "chart"     = @("create chart", "add chart", "make chart", "insert chart", "create graph", "add graph", "plot", "bar chart", "line chart", "pie chart")
        "delete"    = @("delete", "remove", "clear", "erase", "drop", "eliminate")
        "insert"    = @("insert", "add row", "add column", "add sheet", "create sheet", "new sheet", "new row")
        "hide"      = @("hide column", "hide row", "hide sheet", "conceal")
        "unhide"    = @("unhide", "show column", "show row", "show sheet", "reveal", "display sheet")
        "merge"     = @("merge", "combine cells", "join cells", "consolidate")
        "split"     = @("split", "separate", "divide", "unmerge", "text to columns")
        "protect"   = @("protect", "lock sheet", "password protect", "secure")
        "unprotect" = @("unprotect", "unlock", "remove protection")
        "find"      = @("find and replace", "search and replace", "find", "replace all", "substitute")
        "validate"  = @("validation", "validate", "dropdown", "restrict input", "data validation")
        "pivot"     = @("pivot table", "pivottable", "create pivot", "add pivot")
        "pdf"       = @("save as pdf", "export pdf", "print to pdf", "convert to pdf")
    }

    $lower = $StepText.ToLower()
    $found = @()

    foreach ($action in $actions.GetEnumerator()) {
        foreach ($keyword in $action.Value) {
            if ($lower.Contains($keyword)) {
                $found += @{
                    Action  = $action.Key
                    Keyword = $keyword
                    Index   = $lower.IndexOf($keyword)
                }
                break  # only match first keyword per action category
            }
        }
    }

    # Sort by position in text (first mentioned = primary action)
    $found = $found | Sort-Object { $_.Index }
    return $found
}

function Find-TargetKeywords {
    # Find what the action operates on
    param([string]$StepText)

    $targets = @{
        "column"   = '(?i)\bcolumns?\s+([A-Z](?:\s*(?:through|to|thru|-)\s*[A-Z])?|\b[A-Z]\b)'
        "row"      = '(?i)\brows?\s+(\d+(?:\s*(?:through|to|thru|-)\s*\d+)?)'
        "cell"     = '(?i)\bcells?\s+([A-Z]+\d+(?:\s*(?:through|to|thru|:|-)\s*[A-Z]+\d+)?)'
        "range"    = '(?i)\brange\s+([A-Z]+\d+\s*:\s*[A-Z]+\d+|[A-Z]+\d+)'
        "sheet"    = '(?i)(?:sheet|worksheet|tab)\s+(?:called\s+|named\s+)?["\x27]?(\w[\w\s]*?)["\x27]?(?:\s|$|,|\.)'
        "workbook" = '(?i)(?:workbook|file|spreadsheet)\s+(?:called\s+|named\s+)?["\x27]?([^"\x27,\.]+)["\x27]?'
    }

    $found = @{}

    foreach ($t in $targets.GetEnumerator()) {
        $match = [regex]::Match($StepText, $t.Value)
        if ($match.Success) {
            $val = $match.Groups[1].Value.Trim()
            $found[$t.Key] = $val
        }
    }

    # Also check for bare cell references like A1 or A1:B10
    # Won't catch lowercase refs or named ranges, but those are rare in process notes
    $cellRef = [regex]::Match($StepText, '(?<!\w)([A-Z]{1,3}\d+(?:\s*:\s*[A-Z]{1,3}\d+)?)(?!\w)')
    if ($cellRef.Success -and -not $found.ContainsKey("range") -and -not $found.ContainsKey("cell")) {
        $found["range"] = $cellRef.Groups[1].Value -replace '\s', ''
    }

    return $found
}

function Find-QualifierKeywords {
    # Detect conditionals, loops, and scope qualifiers
    param([string]$StepText)

    $lower = $StepText.ToLower()
    $qualifiers = @()

    # Conditional patterns
    $condPatterns = @(
        '(?i)\bif\s+(.+?)\s+(?:then|,)',
        '(?i)\bwhen\s+(.+?)\s+(?:then|,)',
        '(?i)\bwhere\s+(.+?)(?:\s*$|\s*,)',
        '(?i)\bunless\s+(.+?)(?:\s*$|\s*,)'
    )
    foreach ($pat in $condPatterns) {
        $m = [regex]::Match($StepText, $pat)
        if ($m.Success) {
            $qualifiers += @{
                Type      = "conditional"
                Condition = $m.Groups[1].Value.Trim()
                Full      = $m.Value
            }
        }
    }

    # Loop patterns
    if ($lower -match '\b(for each|for every|each|every|all|loop through|iterate)\b') {
        $loopTarget = ""
        $m = [regex]::Match($StepText, '(?i)(?:for\s+)?(?:each|every)\s+(\w+)')
        if ($m.Success) { $loopTarget = $m.Groups[1].Value }
        $qualifiers += @{
            Type   = "loop"
            Target = $loopTarget
        }
    }

    # Until / while
    if ($lower -match '\b(until|while|as long as)\b') {
        $m = [regex]::Match($StepText, '(?i)(?:until|while|as long as)\s+(.+?)(?:\s*$|\s*,)')
        $cond = ""
        if ($m.Success) { $cond = $m.Groups[1].Value.Trim() }
        $qualifiers += @{
            Type      = "until"
            Condition = $cond
        }
    }

    return $qualifiers
}

function Resolve-References {
    # Resolve contextual references like "the same sheet", "that column", etc.
    param(
        [array]$ParsedSteps
    )

    $lastSheet = "Sheet1"
    $lastColumn = "A"
    $lastRange = "A1"
    $lastWorkbook = "ThisWorkbook"

    foreach ($step in $ParsedSteps) {
        $text = $step.Text.ToLower()

        # Update context from this step's explicit references
        if ($step.Targets.ContainsKey("sheet")) {
            $lastSheet = $step.Targets["sheet"]
        }
        if ($step.Targets.ContainsKey("column")) {
            $lastColumn = $step.Targets["column"]
        }
        if ($step.Targets.ContainsKey("range")) {
            $lastRange = $step.Targets["range"]
        }
        if ($step.Targets.ContainsKey("workbook")) {
            $lastWorkbook = $step.Targets["workbook"]
        }

        # Resolve implicit references
        if ($text -match '(?:the\s+)?same\s+sheet' -and -not $step.Targets.ContainsKey("sheet")) {
            $step.Targets["sheet"] = $lastSheet
        }
        if ($text -match '(?:that|the)\s+column' -and -not $step.Targets.ContainsKey("column")) {
            $step.Targets["column"] = $lastColumn
        }
        if ($text -match '(?:that|the)\s+range' -and -not $step.Targets.ContainsKey("range")) {
            $step.Targets["range"] = $lastRange
        }

        # Store resolved context on the step
        $step.ResolvedSheet    = if ($step.Targets.ContainsKey("sheet")) { $step.Targets["sheet"] } else { $lastSheet }
        $step.ResolvedColumn   = if ($step.Targets.ContainsKey("column")) { $step.Targets["column"] } else { $lastColumn }
        $step.ResolvedRange    = if ($step.Targets.ContainsKey("range")) { $step.Targets["range"] } else { $lastRange }
        $step.ResolvedWorkbook = if ($step.Targets.ContainsKey("workbook")) { $step.Targets["workbook"] } else { $lastWorkbook }
    }

    return $ParsedSteps
}

function Set-SmartDefaults {
    # Fill in missing info with reasonable defaults
    param([hashtable]$Step)

    if (-not $Step.Targets.ContainsKey("sheet") -and -not $Step.ContainsKey("ResolvedSheet")) {
        $Step.ResolvedSheet = "Sheet1"
    }
    if (-not $Step.Targets.ContainsKey("range") -and -not $Step.ContainsKey("ResolvedRange")) {
        # Try to infer from the action
        $primary = if ($Step.Actions.Count -gt 0) { $Step.Actions[0].Action } else { "" }
        switch ($primary) {
            "format"    { $Step.ResolvedRange = "A1:Z1" }   # header row probably
            "sort"      { $Step.ResolvedRange = "A1:Z1000" }
            "filter"    { $Step.ResolvedRange = "A1:Z1000" }
            "delete"    { $Step.ResolvedRange = "A:A" }
            "calculate" { $Step.ResolvedRange = "A1" }
            default     { $Step.ResolvedRange = "A1" }
        }
    }

    return $Step
}

function ConvertTo-ParsedSteps {
    # Main parsing pipeline: raw text -> fully parsed step objects
    param([string]$RawText)

    $rawSteps = Split-IntoSteps -RawText $RawText
    $parsed = @()

    foreach ($raw in $rawSteps) {
        $step = @{
            Number     = $raw.Number
            Text       = $raw.Text
            Raw        = $raw.Raw
            Actions    = Find-ActionKeywords -StepText $raw.Text
            Targets    = Find-TargetKeywords -StepText $raw.Text
            Qualifiers = Find-QualifierKeywords -StepText $raw.Text
        }

        $step = Set-SmartDefaults -Step $step
        $parsed += $step
    }

    $parsed = Resolve-References -ParsedSteps $parsed

    return $parsed
}

function Get-StepSummary {
    # Return a human-readable summary of what was detected in each step
    param([hashtable]$Step)

    $parts = @()
    $parts += "Step $($Step.Number): $($Step.Text)"

    if ($Step.Actions.Count -gt 0) {
        $actionList = ($Step.Actions | ForEach-Object { $_.Action }) -join ", "
        $parts += "  Actions: $actionList"
    }
    else {
        $parts += "  Actions: (none detected)"
    }

    if ($Step.Targets.Count -gt 0) {
        $targetList = ($Step.Targets.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ", "
        $parts += "  Targets: $targetList"
    }

    if ($Step.Qualifiers.Count -gt 0) {
        $qualList = ($Step.Qualifiers | ForEach-Object { $_.Type }) -join ", "
        $parts += "  Qualifiers: $qualList"
    }

    return ($parts -join "`n")
}

function Get-AmbiguityWarnings {
    # Flag steps that could be interpreted multiple ways
    param([hashtable]$Step)

    $warnings = @()

    if ($Step.Actions.Count -eq 0) {
        $warnings += "No action keyword detected - step may not generate code"
    }

    if ($Step.Actions.Count -gt 2) {
        $warnings += "Multiple actions detected - step may need to be split"
    }

    $text = $Step.Text.ToLower()
    # pronouns without a clear antecedent are the #1 source of bad codegen
    if ($text -match '\b(it|this|that|them|those|these)\b' -and $Step.Targets.Count -eq 0) {
        $warnings += "Pronoun reference without clear target - using defaults"
    }

    if ($text -match '\ball\b' -and $Step.Qualifiers.Count -eq 0) {
        $warnings += "'All' detected but scope is ambiguous"
    }

    return $warnings
}
